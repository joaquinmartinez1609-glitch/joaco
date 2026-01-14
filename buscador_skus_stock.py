"""
buscador_skus_stock.py

Verifica existencia de productos en 5 proveedores:
 - LA BOMBA
 - MEDIIMPORT
 - JTECH
 - DIEGO
 - INCREIBLES

Actualiza únicamente la columna "Stock" del Excel original (preservando estilos).
"""

import os
import re
import time
import sys
import logging
from dataclasses import dataclass
from typing import Optional, Dict, Any, Tuple, Callable, List, Iterable
import requests
import pandas as pd
from tkinter import Tk
from tkinter.filedialog import askopenfilename
from openpyxl import load_workbook
from bs4 import BeautifulSoup

# ---------------------------
# Config
# ---------------------------
LOG_FILENAME = "log.txt"
CANT_MAX_EVAL = 10000

DEFAULT_STOCK_VALUE = 20

SLEEP_SHORT = 0.10
SLEEP_MEDIIMPORT = 0.15
REQUEST_RETRIES = 2
RETRY_BACKOFF = 0.5

# ---------------------------
# Logging (file + console)
# ---------------------------
logger = logging.getLogger("sku_fetcher")
logger.setLevel(logging.INFO)
if logger.handlers:
    for h in logger.handlers:
        logger.removeHandler(h)

fh = logging.FileHandler(LOG_FILENAME, mode="w", encoding="utf-8")
ch = logging.StreamHandler(sys.stdout)
formatter = logging.Formatter("%(asctime)s | %(levelname)s | %(message)s", "%Y-%m-%d %H:%M:%S")
fh.setFormatter(formatter)
ch.setFormatter(formatter)


class ConsoleFilter(logging.Filter):
    def filter(self, record):
        if record.levelno >= logging.ERROR:
            return True
        return bool(getattr(record, "console", False))


ch.addFilter(ConsoleFilter())

logger.addHandler(fh)
logger.addHandler(ch)


def log(msg: str, level: str = "info", console: bool = False):
    extra = {"console": bool(console)}
    if level == "warning":
        logger.warning(msg, extra=extra)
    elif level == "error":
        logger.error(msg, extra=extra)
    else:
        logger.info(msg, extra=extra)
    if console:
        print(msg)


# ---------------------------
# Stock detection helpers (signals & logic)
# ---------------------------
OUT_SIGNALS = [
    "sin stock",
    "fuera de stock",
    "outofstock",
    "product-stock out-of-stock",
    "out-of-stock",
]

IN_SIGNALS = [
    "instock",
    "in-stock",
    "product-stock in-stock",
]

PURCHASE_SIGNALS = [
    "add-to-cart",
    "add_to_cart_button",
    "ajax_add_to_cart",
    "añadir al carrito",
]


@dataclass
class StockDecision:
    stock: int
    activo: int
    paused: int


def _contains_any(text_lower: str, needles: Iterable[str]) -> bool:
    return any(n in text_lower for n in needles)


def normalize_string(value: object) -> str:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    return str(value).strip()


def normalize_int(value: object) -> Optional[int]:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    if isinstance(value, int):
        return value
    text = str(value).strip()
    if text == "":
        return None
    try:
        return int(text)
    except ValueError:
        return None


def extract_product_block_by_sku(html: str, sku: str) -> Optional[str]:
    """
    Intenta aislar el bloque del producto en un LISTADO usando data-product_sku="SKU".
    Si no lo encuentra, retorna None.
    """
    soup = BeautifulSoup(html, "lxml")
    node = soup.find(attrs={"data-product_sku": str(sku)})
    if not node:
        return None

    container = node
    for _ in range(6):
        if not container:
            break
        cls = " ".join(container.get("class", [])) if hasattr(container, "get") else ""
        if container.name in ("li", "article", "div") and ("product" in cls or container.name == "li"):
            return str(container)
        container = container.parent

    return str(node)


def extract_qty_from_product_page(html: str) -> Optional[int]:
    """
    Para página de producto: busca input name="quantity" y toma el atributo max (ej max="88")
    """
    soup = BeautifulSoup(html, "lxml")
    qty_input = soup.find("input", attrs={"name": "quantity"})
    if not qty_input:
        return None
    maxv = qty_input.get("max")
    if not maxv:
        return None
    return normalize_int(maxv)


def detect_stock_and_qty(html: str, sku: str) -> Tuple[bool, Optional[int], str]:
    """
    Devuelve (in_stock, qty, evidence)
    - in_stock: True/False
    - qty: int o None si no se pudo obtener
    - evidence: texto para debug

    Reglas:
      - Regla A (Out of stock) con prioridad.
      - Regla B (In stock) solo si NO disparó A y, preferiblemente, hay botón de compra.
      - Si no hay señales concluyentes -> conservador -> fuera de stock.
    """
    h = html.lower()

    block = extract_product_block_by_sku(html, sku)
    if block:
        b = block.lower()

        # Regla A - Out of stock (prioridad alta)
        if _contains_any(b, OUT_SIGNALS) or "outofstock" in b:
            return False, 0, "LIST: out-of-stock signal in block"

        if re.search(r"product-message[^>]*>\s*fuera de stock", b):
            return False, 0, "LIST: product-message 'Fuera de Stock' in block"

        # Regla B - In stock (solo si NO disparó A)
        if _contains_any(b, IN_SIGNALS) or "instock" in b:
            # verificar botón add-to-cart dentro del bloque para mayor seguridad
            if re.search(r"\?add-to-cart=|add_to_cart_button|ajax_add_to_cart", b):
                return True, None, "LIST: instock + add-to-cart button in block"
            return True, None, "LIST: instock signal in block (no qty)"

        return False, 0, "LIST: sku found but no clear stock signals (conservative=out)"

    # Si no hay bloque en listado, intentar detectar en PDP (product detail page)
    # Buscar patrón clásico SKU dentro de HTML
    if re.search(rf"data-product_sku=["']?{re.escape(str(sku))}["']?", html, re.IGNORECASE) or re.search(
        rf"class=["']sku["']>\s*{re.escape(str(sku))}\s*<", html, re.IGNORECASE
    ):
        # PDP signals
        if _contains_any(h, OUT_SIGNALS):
            return False, 0, "PDP: out-of-stock signal"
        if _contains_any(h, IN_SIGNALS) or "instock" in h:
            qty = extract_qty_from_product_page(html)
            return True, qty, f"PDP: in-stock signal, qty={qty}"
        return False, 0, "PDP: sku matched but no clear signals (conservative=out)"

    # No encontrado
    return False, 0, "SKU not found in HTML (conservative=out)"


def decide_stock_from_supplier(stock_en_proveedor: Optional[int]) -> StockDecision:
    if stock_en_proveedor is None:
        stock_en_proveedor = 0
    if stock_en_proveedor >= 10:
        return StockDecision(stock=20, activo=1, paused=0)
    return StockDecision(stock=0, activo=0, paused=1)


# ---------------------------
# Parsers (Diego / Increibles)
# ---------------------------
def parser_diego(response: requests.Response) -> Optional[str]:
    try:
        data = response.json()
    except Exception:
        return None
    if not isinstance(data, list) or not data:
        return None
    candidate = None
    for item in data:
        text = str(item.get("text", "") or "").strip().lower()
        if "ver todos" in text:
            continue
        if item.get("tiene_precio") or item.get("mostrar_boton_comprar"):
            candidate = item
            break
        if candidate is None:
            candidate = item
    if not candidate or not isinstance(candidate, dict):
        return None
    text = candidate.get("text", "") or ""
    precio = candidate.get("precio", "") or ""
    stock = candidate.get("stock", "")
    url = candidate.get("url", "") or ""
    if url and url.startswith("/"):
        url = "https://www.diego.com.uy" + url
    parts = [p for p in [text.strip(), str(precio).strip(), f"stock:{stock}" if stock != "" else ""] if p]
    if url:
        parts.append(url)
    return " | ".join(parts) if parts else None


def parser_increibles(response: requests.Response) -> Optional[str]:
    try:
        data = response.json()
    except Exception:
        return None
    if not isinstance(data, dict):
        return None
    suggestions = data.get("suggestions") or []
    if not isinstance(suggestions, list) or not suggestions:
        return None
    for s in suggestions:
        if not isinstance(s, dict):
            continue
        if s.get("no_results") or s.get("products_not_found"):
            return None
        value_field = (s.get("value") or "").strip().lower()
        if value_field in ("no hay resultados.", "no hay resultados"):
            return None
    chosen = None
    for s in suggestions:
        if not isinstance(s, dict):
            continue
        sku_field = (s.get("sku") or "").strip()
        price_field = (s.get("price") or "").strip()
        value_field = (s.get("value") or "").strip()
        if sku_field or price_field or s.get("permalink"):
            chosen = s
            break
        if chosen is None and value_field and "no hay resultados" not in value_field.lower():
            chosen = s
    if not chosen:
        return None
    value = chosen.get("value", "") or ""
    price = chosen.get("price", "") or ""
    permalink = chosen.get("permalink", "") or ""
    sku_field = chosen.get("sku", "") or ""
    sku_field_clean = None
    m = re.search(r"(\d{2,4}-\d{1,4})", sku_field)
    if m:
        sku_field_clean = m.group(1)
    parts = [p for p in [value.strip(), str(price).strip(), sku_field_clean or sku_field.strip(), permalink.strip()] if p]
    return " | ".join(parts) if parts else None


# ---------------------------
# Extractors by provider
# ---------------------------
def extraer_codigo_base(sku_raw: Any) -> Optional[str]:
    if pd.isna(sku_raw):
        return None
    sku = str(sku_raw).strip()
    if not sku:
        return None
    return sku.split(" ")[0].strip()


def extraer_sku_bomba(sku_raw: Any) -> Optional[str]:
    """
    Extrae SKU para La Bomba.
    Casos:
      - Si comienza con 'BOMBA2' (ej. 'BOMBA2 5209' o 'BOMBA2-5209'), devuelve '5209'
      - Si comienza con 4 o 5 dígitos, devuelve esos dígitos
    """
    if pd.isna(sku_raw):
        return None
    s = str(sku_raw).strip()
    # caso BOMBA2 prefix
    m_pref = re.match(r"^BOMBA2[\s-]*([0-9]{3,6})", s, re.IGNORECASE)
    if m_pref:
        return m_pref.group(1)
    # caso normal: comienza con 4 o 5 dígitos
    m = re.match(r"^(\d{4,5})", s)
    return m.group(1) if m else None


def extraer_sku_jtech(sku_raw: Any) -> Optional[str]:
    if pd.isna(sku_raw):
        return None
    s = str(sku_raw).strip().upper()
    m = re.search(r"\b[A-Z]{2,5}[A-Z]\d+[A-Z]\b", s)
    return m.group(0) if m else None


def extraer_sku_mediimport(sku_raw: Any) -> Optional[str]:
    if pd.isna(sku_raw):
        return None
    s = str(sku_raw).strip().upper()
    m = re.search(r"\b[A-Z0-9]+(?:-[A-Z0-9]+)*\b", s)
    return m.group(0) if m else None


# ---------------------------
# Detectors
# ---------------------------
def detector_diego(code: str) -> bool:
    if not code:
        return False
    c = code.strip()
    if "-" in c:
        return False
    return bool(re.search(r"[A-Z]", c, re.IGNORECASE))


def detector_increibles(code: str) -> bool:
    if not code:
        return False
    return bool(re.match(r"^\d{3}-\d{2,4}$", code.strip()))


# ---------------------------
# HTTP helpers with retries
# ---------------------------
def post_with_retries(url: str, data=None, json_payload=None, headers=None, timeout=12, retries=REQUEST_RETRIES) -> Optional[requests.Response]:
    attempt = 0
    while attempt < retries:
        try:
            if json_payload is not None:
                r = requests.post(url, json=json_payload, headers=headers or {"User-Agent": "sku-stock-fetcher/1.0"}, timeout=timeout)
            else:
                r = requests.post(url, data=data, headers=headers or {"User-Agent": "sku-stock-fetcher/1.0"}, timeout=timeout)
            return r
        except Exception as e:
            attempt += 1
            log(f"   ⚠️ POST error attempt {attempt} to {url}: {e}", level="warning")
            if attempt < retries:
                time.sleep(RETRY_BACKOFF * attempt)
    return None


def hacer_get(url: str, timeout: int = 10, headers: Optional[Dict[str, str]] = None) -> Optional[requests.Response]:
    try:
        res = requests.get(url, timeout=timeout, headers=headers or {"User-Agent": "sku-stock-fetcher/1.0"})
        return res
    except Exception as e:
        log(f"   ⚠️ Error en GET {url}: {e}", level="warning")
        return None


# ---------------------------
# Helpers specific to La Bomba
# ---------------------------
def extract_product_link_from_bomba_ajax(html: str, sku: str) -> Tuple[bool, Optional[str]]:
    """
    Extrae href a producto dentro del HTML del listado AJAX de La Bomba.
    Devuelve (found_in_listing, product_url).
    """
    block = extract_product_block_by_sku(html, sku)
    if not block:
        return False, None
    soup = BeautifulSoup(block, "lxml")
    a = soup.select_one("a[href*='/producto/'], a[href*='/index.php/producto/']")
    if not a:
        return True, None
    href = a.get("href", "").strip()
    if not href:
        return True, None
    if href.startswith("/"):
        href = "https://www.labomba.com.uy" + href
    return True, href


def evaluar_stock_bomba_pdp(html: str) -> Tuple[int, str]:
    text_lower = html.lower()
    if _contains_any(text_lower, OUT_SIGNALS):
        return 0, "OUT"

    has_in_signal = _contains_any(text_lower, IN_SIGNALS)
    has_purchase_signal = _contains_any(text_lower, PURCHASE_SIGNALS)
    if not (has_in_signal and has_purchase_signal):
        return 0, "unknown->0"

    return 20, "IN"


def buscar_bomba(sku_bomba: str) -> Tuple[bool, str, Optional[int]]:
    """
    Busca en La Bomba siguiendo flujo de 2 pasos:
    1) Verificar existencia en listado por SKU.
    2) Si existe, entrar a PDP y validar stock/cantidad.

    Devuelve (found_in_listing, mensaje, stock_override).
    - stock_override es 20/0 cuando se pudo determinar en PDP, o 0 cuando no hay certeza.
    """
    url = "https://www.labomba.com.uy/wp-admin/admin-ajax.php"
    data = {
        "cache": "false",
        "type": "POST",
        "action": "ajax_search",
        "beforeSend": "",
        "keyword": sku_bomba,
        "selected_cat": ""
    }
    headers = {
        "User-Agent": "Mozilla/5.0",
        "Accept": "/",
        "X-Requested-With": "XMLHttpRequest",
        "Content-Type": "application/x-www-form-urlencoded; charset=UTF-8",
        "Referer": "https://www.labomba.com.uy/"
    }
    r = post_with_retries(url, data=data, headers=headers)
    if not r:
        log(f"LaBomba DEBUG sku={sku_bomba} found_in_listing=False product_url=None rule=no_response")
        return False, "No response", None
    if r.status_code != 200:
        log(f"LaBomba DEBUG sku={sku_bomba} found_in_listing=False product_url=None rule=http_{r.status_code}")
        return False, f"HTTP {r.status_code}", None

    text = r.text
    text_lower = text.lower()

    # Si no hay resultados explícitos
    if "no results found" in text_lower or "no results found for" in text_lower or "no se encontraron" in text_lower:
        log(f"LaBomba DEBUG sku={sku_bomba} found_in_listing=False product_url=None rule=no_results")
        return False, "No results", None

    found_in_listing, product_url = extract_product_link_from_bomba_ajax(text, sku_bomba)
    if not found_in_listing:
        log(f"LaBomba DEBUG sku={sku_bomba} found_in_listing=False product_url=None rule=not_in_listing")
        return False, "SKU not found in listing", None

    if not product_url:
        log(f"LaBomba DEBUG sku={sku_bomba} found_in_listing=True product_url=None rule=listing_no_link")
        return True, "Listing found but no product URL", 0

    r2 = hacer_get(product_url)
    if not r2 or r2.status_code != 200:
        log(f"LaBomba DEBUG sku={sku_bomba} found_in_listing=True product_url={product_url} rule=pdp_fetch_failed")
        return True, f"Product page fetch failed ({r2.status_code if r2 else 'No Response'})", 0

    stock_value, rule = evaluar_stock_bomba_pdp(r2.text)
    log(
        f"LaBomba DEBUG sku={sku_bomba} found_in_listing=True product_url={product_url} rule={rule}"
    )
    return True, f"LaBomba PDP rule={rule}", stock_value


# ---------------------------
# Buscar otros proveedores
# ---------------------------
def buscar_jtech(sku_jtech: str) -> Tuple[bool, str, Optional[int]]:
    url = "https://jtech.com.uy/?wc-ajax=aws_action"
    data = {
        "action": "aws_action",
        "keyword": sku_jtech,
        "aws_page": "4877",
        "aws_tax": "",
        "lang": "",
        "pageurl": "https://jtech.com.uy/",
        "typedata": "json"
    }
    headers = {
        "User-Agent": "Mozilla/5.0",
        "Accept": "application/json, text/javascript, /; q=0.01",
        "X-Requested-With": "XMLHttpRequest",
        "Referer": "https://jtech.com.uy/"
    }
    r = post_with_retries(url, data=data, headers=headers)
    if not r:
        return False, "No response", None
    if r.status_code != 200:
        return False, f"HTTP {r.status_code}", None
    try:
        js = r.json()
    except Exception as e:
        return False, f"JSON parse error: {e}", None
    prods = js.get("products") if isinstance(js, dict) else None
    if prods and isinstance(prods, list) and len(prods) > 0:
        first = prods[0]
        title = first.get("title") if isinstance(first, dict) else ""
        sku_field = first.get("sku") if isinstance(first, dict) else ""
        return True, f"Jtech product: {title} | sku: {sku_field}", None
    return False, "No products", None


def buscar_mediimport(sku_medi: str) -> Tuple[bool, str, Optional[int]]:
    url = "https://www.mediimport.com/website/snippet/autocomplete"
    data = {
        "search_type": "products",
        "term": sku_medi,
        "order": "name asc",
        "limit": 5,
        "max_nb_chars": 99
    }
    headers = {
        "User-Agent": "Mozilla/5.0",
        "Content-Type": "application/x-www-form-urlencoded",
        "Accept": "application/json"
    }
    r = post_with_retries(url, data=data, headers=headers)
    if not r:
        return False, "No response", None
    if r.status_code != 200:
        return False, f"HTTP {r.status_code}", None
    try:
        js = r.json()
    except Exception as e:
        return False, f"JSON parse error: {e}", None
    results_count = js.get("results_count") if isinstance(js, dict) else None
    if results_count is None:
        results = js.get("results") if isinstance(js, dict) else None
        if results and isinstance(results, list) and len(results) > 0:
            return True, f"Mediimport products: {len(results)}", None
        return False, "No results", None
    else:
        if results_count > 0:
            return True, f"Mediimport results_count={results_count}", None
        return False, "results_count=0", None


def buscar_diego_by_get(code: str) -> Tuple[bool, str, Optional[int]]:
    url = f"https://www.diego.com.uy/productos/scripts/buscador_dinamico_productos.php?p=0&idc=Categor%EDas...&q={code}"
    r = hacer_get(url)
    if not r:
        return False, "No response", None
    if r.status_code != 200:
        return False, f"HTTP {r.status_code}", None
    try:
        msg = parser_diego(r)
    except Exception as e:
        return False, f"parse error: {e}", None
    if msg:
        return True, f"Diego parser: {msg}", None
    return False, "No usable result", None


def buscar_increibles_by_get(code: str) -> Tuple[bool, str, Optional[int]]:
    url = f"https://www.increibles.com.uy/wp-admin/admin-ajax.php?action=woodmart_ajax_search&number=20&post_type=product&query={code}"
    r = hacer_get(url)
    if not r:
        return False, "No response", None
    if r.status_code != 200:
        return False, f"HTTP {r.status_code}", None
    try:
        msg = parser_increibles(r)
    except Exception as e:
        return False, f"parse error: {e}", None
    if msg:
        return True, f"Increibles parser: {msg}", None
    return False, "No usable result", None


# ---------------------------
# Write stock safe
# ---------------------------
def write_stock_back_to_workbook(path_excel: str, df: pd.DataFrame, stock_col: str):
    wb = load_workbook(path_excel)
    ws = wb.active
    header_row = 1
    max_col = ws.max_column
    excel_stock_col_idx = None
    for col_idx in range(1, max_col + 1):
        cell_val = ws.cell(row=header_row, column=col_idx).value
        if cell_val and str(cell_val).strip().lower() == stock_col.strip().lower():
            excel_stock_col_idx = col_idx
            break
    if excel_stock_col_idx is None:
        excel_stock_col_idx = max_col + 1
        ws.cell(row=header_row, column=excel_stock_col_idx).value = stock_col
    for df_idx, _ in df.iterrows():
        excel_row = int(df_idx) + 2
        val = df.at[df_idx, stock_col]
        if pd.isna(val):
            ws.cell(row=excel_row, column=excel_stock_col_idx).value = None
        else:
            ws.cell(row=excel_row, column=excel_stock_col_idx).value = val
    wb.save(path_excel)


# ---------------------------
# Simple cache for identical queries
# ---------------------------
_query_cache: Dict[Tuple[str, str], Tuple[bool, str, Optional[int]]] = {}


def cached_query(provider: str, key: str, func: Callable[[], Tuple[bool, str, Optional[int]]]):
    cache_key = (provider, key)
    if cache_key in _query_cache:
        return _query_cache[cache_key]
    res = func()
    _query_cache[cache_key] = res
    return res


# ---------------------------
# Providers registry (ordered)
# ---------------------------
PROVIDERS: List[Dict[str, Any]] = [
    {
        "name": "La Bomba",
        "applicator": lambda sku_raw, code: extraer_sku_bomba(sku_raw),
        "search": lambda key: buscar_bomba(key),
        "exclusive": True,
        "sleep_after": SLEEP_SHORT,
    },
    {
        "name": "Diego (explicit)",
        "applicator": lambda sku_raw, code: (str(code) if "DIEGO" in str(sku_raw).upper() else None),
        "search": lambda key: buscar_diego_by_get(key),
        "exclusive": True,
        "sleep_after": SLEEP_SHORT,
    },
    {
        "name": "Increibles",
        "applicator": lambda sku_raw, code: (str(code) if (code is not None and detector_increibles(str(code))) else None),
        "search": lambda key: buscar_increibles_by_get(key),
        "exclusive": True,
        "sleep_after": SLEEP_SHORT,
    },
    {
        "name": "Diego",
        "applicator": lambda sku_raw, code: (str(code) if (code is not None and detector_diego(str(code))) else None),
        "search": lambda key: buscar_diego_by_get(key),
        "exclusive": True,
        "sleep_after": SLEEP_SHORT,
    },
    {
        "name": "Jtech",
        "applicator": lambda sku_raw, code: extraer_sku_jtech(sku_raw),
        "search": lambda key: buscar_jtech(key),
        "exclusive": True,
        "sleep_after": SLEEP_SHORT,
    },
    {
        "name": "Mediimport",
        "applicator": lambda sku_raw, code: extraer_sku_mediimport(sku_raw),
        "search": lambda key: buscar_mediimport(key),
        "exclusive": True,
        "sleep_after": SLEEP_MEDIIMPORT,
    },
]


# ---------------------------
# Main processing
# ---------------------------
def elegir_archivo_excel() -> str:
    excel_files = [f for f in os.listdir(".") if f.lower().endswith((".xlsx", ".xls"))]
    if excel_files:
        log("📄 Archivos Excel encontrados en la raíz:", console=False)
        for i, f in enumerate(excel_files, 1):
            log(f"  {i}. {f}")
        if len(excel_files) == 1:
            return excel_files[0]
        try:
            sel = int(input("Seleccioná el número del archivo a usar: ").strip())
            return excel_files[sel - 1]
        except Exception:
            return excel_files[0]
    log("📂 No se encontró ningún Excel en la raíz. Seleccioná uno manualmente...", console=False)
    Tk().withdraw()
    path = askopenfilename(title="Selecciona el archivo Excel", filetypes=[("Archivos Excel", "*.xlsx *.xls")])
    if not path:
        raise FileNotFoundError("No seleccionaste un archivo Excel.")
    return path


def procesar_file(path_excel: str, columna_sku_name: str = "SKU"):
    log(f"📂 Leyendo archivo: {path_excel}", console=True)
    df = pd.read_excel(path_excel)

    if columna_sku_name not in df.columns:
        posibles = [c for c in df.columns if "sku" in c.lower() or "codigo" in c.lower()]
        if not posibles:
            raise ValueError("No se encontró una columna de SKU. Asegurate que exista 'SKU' o 'Codigo'.")
        columna_sku_name = posibles[0]
        log(f"🔎 Usando columna detectada para SKU: {columna_sku_name}")

    stock_col = None
    for c in df.columns:
        if c.lower() == "stock":
            stock_col = c
            break
    if stock_col is None:
        for c in df.columns:
            if "stock" in c.lower():
                stock_col = c
                break
    if stock_col is None:
        stock_col = "Stock"
        df[stock_col] = pd.NA
        log("ℹ️ No se encontró columna 'Stock'. Se creará la columna 'Stock' (vacía).")

    resumen = []
    df["codigo_base"] = df[columna_sku_name].apply(extraer_codigo_base)

    cantidad = 0
    total_filas = len(df)
    log(f"🔢 Total de filas a evaluar: {total_filas}", console=True)

    for idx, row in df.iterrows():
        nro_actual = cantidad + 1
        progreso = f"[{nro_actual}/{total_filas}]"

        sku_original = row[columna_sku_name]
        if pd.isna(sku_original) or str(sku_original).strip() == "":
            log(f"{progreso} SKU vacío/indefinido -> SKIP")
            resumen.append({"SKU": sku_original, "Fuente": "SKIP", "Mensaje": "", "StockFinal": row.get(stock_col)})
            cantidad += 1
            continue

        codigo = row["codigo_base"]

        encontrado = False
        mensaje = ""
        fuente = ""
        made_request = False

        for prov in PROVIDERS:
            try:
                key = prov["applicator"](sku_original, codigo)
            except Exception as e:
                log(f"{progreso} Aplicator error en {prov['name']}: {e}", level="warning")
                continue

            if not key:
                continue

            fuente = prov["name"]
            log(f"{progreso} [{sku_original}] -> Probando {fuente} con '{key}' ...")
            ok, msg, stock_override = cached_query(fuente.lower(), str(key), lambda: prov["search"](str(key)))
            made_request = True
            mensaje = msg

            if ok:
                if fuente == "La Bomba":
                    df.at[idx, stock_col] = stock_override if stock_override is not None else 0
                    log(f"{progreso}   ✅ {fuente} encontró: {msg} -> Stock puesto a {df.at[idx, stock_col]}")
                else:
                    df.at[idx, stock_col] = DEFAULT_STOCK_VALUE
                    log(f"{progreso}   ✅ {fuente} encontró: {msg} -> Stock puesto a {DEFAULT_STOCK_VALUE}")
                resumen.append({"SKU": sku_original, "Fuente": fuente, "Mensaje": msg, "StockFinal": df.at[idx, stock_col]})
                cantidad += 1
                time.sleep(prov.get("sleep_after", SLEEP_SHORT))
                encontrado = True
                if prov.get("exclusive", True):
                    break
                else:
                    continue
            else:
                log(f"{progreso}   ⚠️ {fuente} no encontró: {msg}", level="warning")

        if not encontrado:
            fuente_label = fuente or "Desconocida"
            resumen.append({"SKU": sku_original, "Fuente": fuente_label, "Mensaje": mensaje, "StockFinal": df.at[idx, stock_col]})
            log(f"{progreso} [{sku_original}] -> NO MATCH en proveedores aplicables")

        cantidad += 1
        if made_request and not encontrado:
            time.sleep(SLEEP_SHORT)

        if cantidad >= CANT_MAX_EVAL:
            break

    try:
        if "codigo_base" in df.columns:
            df.drop(columns=["codigo_base"], inplace=True)
        write_stock_back_to_workbook(path_excel, df, stock_col)
        log(f"✅ Archivo original actualizado (solo Stock): {path_excel}", console=True)
    except Exception as e:
        log(f"⚠️ Error al escribir Stock en workbook: {e}", level="warning")
        try:
            df.to_excel(path_excel, index=False)
            log(f"⚠️ Fallback: guardado completo con pandas: {path_excel}", level="warning")
        except Exception as e2:
            log(f"ERROR guardando fallback con pandas: {e2}", level="error")
            raise

    base, ext = os.path.splitext(path_excel)
    out_summary = f"{base}_summary{ext}"
    summary_df = pd.DataFrame(resumen)[["SKU", "Fuente", "Mensaje", "StockFinal"]]
    summary_df.to_excel(out_summary, index=False)
    log(f"✅ Resumen generado: {out_summary}")

    encontrados = sum(1 for r in resumen if r["Fuente"] not in ("SKIP", "Desconocida") and r["Mensaje"])
    total = len(resumen)
    log(f"\n📊 Resumen final: procesadas={total}, encontradas={encontrados}", console=True)
    return path_excel, out_summary


# ---------------------------
# Entrypoint
# ---------------------------
def main():
    try:
        path = elegir_archivo_excel()
        procesar_file(path)
    except Exception as e:
        log(f"ERROR: {e}", level="error", console=True)


if __name__ == "__main__":
    main()
