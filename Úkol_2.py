"""
Retail Price Scraping Agent — LangGraph
========================================
Agentní systém pro scraping cen z českých retailerů (Billa, Penny, Kaufland, Globus, DM).
Používá LangGraph pro orchestraci, Claude Opus 4.6 pro extrakci dat z HTML,
přímé API volání (DM REST, Globus GraphQL) a Playwright pro JS-heavy weby.

Spuštění:
    pip install langchain-anthropic langgraph beautifulsoup4 lxml httpx openpyxl pydantic python-dotenv playwright
    playwright install chromium
    echo "ANTHROPIC_API_KEY=sk-ant-..." > .env
    python Úkol_2.py
"""

# ============================================================================
# SEKCE 0: Importy a konstanty
# ============================================================================

import asyncio
import json
import logging
import operator
import os
import random
import re
import time
from datetime import datetime
from typing import Annotated, Literal, Optional
from urllib.parse import urljoin, quote

from dotenv import load_dotenv
load_dotenv()

from bs4 import BeautifulSoup
from langchain_anthropic import ChatAnthropic
from langchain_core.messages import HumanMessage
from langgraph.graph import END, START, StateGraph
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from pydantic import BaseModel, model_validator
from typing_extensions import TypedDict

try:
    from playwright.async_api import async_playwright
    PLAYWRIGHT_AVAILABLE = True
except ImportError:
    PLAYWRIGHT_AVAILABLE = False

import httpx

logging.basicConfig(level=logging.INFO, format="%(message)s")
logger = logging.getLogger(__name__)

# ============================================================================
# SEKCE 1: Konfigurace
# ============================================================================

MODEL = os.getenv("CLAUDE_MODEL", "claude-opus-4-6")
MAX_PRODUCTS_PER_RETAILER = int(os.getenv("MAX_PRODUCTS", "500"))
REQUEST_DELAY_MIN = 2.0
REQUEST_DELAY_MAX = 5.0
MAX_RETRIES = 3
MAX_PAGE_HTML_LENGTH = 50000

# Konfigurace retailerů — aktualizované URL a metody přístupu
RETAILER_CONFIG = {
    "DM": {
        "method": "api",
        "api_base": "https://product-search.services.dmtech.com/cz/search/crawl",
        "categories": {
            "010000": "Osobní péče",
            "020000": "Vlasová kosmetika",
            "030000": "Dekorativní kosmetika",
            "040000": "Dětské produkty",
            "050000": "Domácnost",
            "060000": "Zdraví",
        },
        "loyalty_program": "dm active beauty",
        "private_labels": [
            "Balea", "alverde", "Denkmit", "Dontodent",
            "babylove", "ebelin", "sundance", "trend !t up",
        ],
    },
    "Globus": {
        "method": "graphql",
        "api_base": "https://globusonline.cz/graphql/",
        "categories": {
            "/k/mlecne-a-chlazene": "Mléčné a chlazené",
            "/k/maso-a-ryby": "Maso a ryby",
            "/k/ovoce-a-zelenina": "Ovoce a zelenina",
            "/k/pecivo-a-cukrarka": "Pečivo",
            "/k/trvanlive-potraviny": "Trvanlivé potraviny",
            "/k/mrazene-potraviny": "Mražené potraviny",
            "/k/napoje-2": "Nápoje",
            "/k/drogerie-a-kosmetika": "Drogerie a kosmetika",
        },
        "loyalty_program": "Globus Bonus",
        "private_labels": ["Globus", "Korrekt", "Naturvell"],
    },
    "Penny": {
        "method": "playwright",
        "base_url": "https://www.penny.cz",
        "categories": {
            "/?tab=offers": "Akční nabídka",
        },
        "loyalty_program": "Penny karta",
        "private_labels": ["Penny", "Karlova Koruna", "Tanja", "Boni"],
    },
    "Billa": {
        "method": "playwright",
        "base_url": "https://www.billa.cz",
        "categories": {
            "/akce": "Akční nabídka",
        },
        "loyalty_program": "Billa Bonus Card",
        "private_labels": ["Clever", "Billa Premium", "Billa Bio", "Chef Select"],
    },
    "Kaufland": {
        "method": "playwright",
        "base_url": "https://www.kaufland.cz",
        "categories": {
            "/akce/aktualni-nabidka.html": "Aktuální nabídka",
        },
        "loyalty_program": "Kaufland Card",
        "private_labels": ["K-Classic", "K-Bio", "K-Favourites", "K-take it veggie"],
    },
}


# ============================================================================
# SEKCE 2: Pydantic model — ProductData
# ============================================================================


class ProductData(BaseModel):
    """Datová struktura pro jeden produkt — 22 polí."""
    nazev_vyrobku: str = ""
    obsah_objem: Optional[float] = None
    merna_jednotka: Optional[str] = None
    regularni_cena: Optional[float] = None
    promocni_cena: Optional[float] = None
    aktualni_cena: Optional[float] = None
    je_v_akci: int = 0
    sleva_procent: Optional[float] = None
    regularni_cena_za_jednotku: Optional[float] = None
    verni_cena: Optional[float] = None
    oznaceni_akce: Optional[str] = None
    kategorie: Optional[str] = None
    podkategorie_1: Optional[str] = None
    podkategorie_2: Optional[str] = None
    privatni_znacka: Optional[str] = None
    ean: Optional[str] = None
    slozeni: Optional[str] = None
    upozorneni: Optional[str] = None
    dodavatel: Optional[str] = None
    url_produktu: Optional[str] = None
    datum_scrapingu: Optional[str] = None
    retailer: Optional[str] = None

    @model_validator(mode="after")
    def compute_derived_fields(self):
        """Vypočítá aktuální cenu, příznak akce a procento slevy."""
        if self.regularni_cena is not None and self.promocni_cena is not None:
            self.aktualni_cena = min(self.regularni_cena, self.promocni_cena)
            self.je_v_akci = 1
            if self.regularni_cena > 0:
                self.sleva_procent = round(
                    (1 - self.promocni_cena / self.regularni_cena) * 100, 1
                )
        elif self.regularni_cena is not None:
            self.aktualni_cena = self.regularni_cena
            self.je_v_akci = 0
        return self


# ============================================================================
# SEKCE 3: Anti-bot utilities
# ============================================================================

USER_AGENTS = [
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:133.0) Gecko/20100101 Firefox/133.0",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/18.2 Safari/605.1.15",
    "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
]


def get_random_ua() -> str:
    return random.choice(USER_AGENTS)


async def throttle():
    """Náhodné zpoždění mezi requesty (anti-bot)."""
    delay = random.uniform(REQUEST_DELAY_MIN, REQUEST_DELAY_MAX)
    await asyncio.sleep(delay)


# ============================================================================
# SEKCE 4: Browser / HTTP helpery
# ============================================================================


async def fetch_page_playwright(url: str) -> Optional[str]:
    """Stáhne stránku přes Playwright headless Chromium."""
    if not PLAYWRIGHT_AVAILABLE:
        logger.warning("  Playwright není nainstalovaný")
        return None

    try:
        async with async_playwright() as p:
            browser = await p.chromium.launch(headless=True)
            context = await browser.new_context(
                user_agent=get_random_ua(),
                locale="cs-CZ",
                viewport={"width": 1920, "height": 1080},
            )
            page = await context.new_page()
            await page.add_init_script(
                "Object.defineProperty(navigator, 'webdriver', {get: () => undefined})"
            )
            await page.goto(url, wait_until="networkidle", timeout=30000)
            await page.wait_for_timeout(3000)
            # Přijmi cookies
            try:
                await page.click('#onetrust-accept-btn-handler', timeout=3000)
                await page.wait_for_timeout(1000)
            except Exception:
                pass
            # Scrolluj pro lazy loading
            await page.evaluate("window.scrollTo(0, document.body.scrollHeight / 2)")
            await page.wait_for_timeout(2000)
            await page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
            await page.wait_for_timeout(2000)
            content = await page.content()
            await browser.close()
            return content
    except Exception as e:
        logger.warning(f"  Playwright chyba pro {url}: {e}")
        return None


def clean_html_for_llm(html: str) -> str:
    """Vyčistí HTML pro zpracování Claude."""
    soup = BeautifulSoup(html, "lxml")
    for tag in soup.find_all(["script", "style", "noscript", "svg", "iframe", "link", "meta"]):
        tag.decompose()
    for tag in soup.find_all(["nav", "footer"]):
        tag.decompose()
    cleaned = str(soup)
    if len(cleaned) > MAX_PAGE_HTML_LENGTH:
        cleaned = cleaned[:MAX_PAGE_HTML_LENGTH]
    return cleaned


# ============================================================================
# SEKCE 5: API scrapery pro DM a Globus
# ============================================================================


async def scrape_dm_category(
    category_id: str, category_name: str, max_products: int = 100
) -> list[ProductData]:
    """Stáhne produkty z DM přes REST API."""
    products = []
    now = datetime.now().isoformat(timespec="seconds")
    page = 0
    page_size = 50

    async with httpx.AsyncClient() as client:
        while len(products) < max_products:
            url = (
                f"https://product-search.services.dmtech.com/cz/search/crawl"
                f"?query=*&searchType=product&type=search"
                f"&pageSize={page_size}&currentPage={page}"
                f"&allCategories.id={category_id}"
            )
            headers = {"User-Agent": get_random_ua(), "Accept": "application/json"}

            try:
                resp = await client.get(url, headers=headers, timeout=15, follow_redirects=True)
                if resp.status_code == 429:
                    wait = 5 + random.uniform(1, 3)
                    logger.info(f"  DM rate limit, čekám {wait:.0f}s...")
                    await asyncio.sleep(wait)
                    resp = await client.get(url, headers=headers, timeout=15, follow_redirects=True)
                if resp.status_code != 200:
                    logger.warning(f"  DM API {resp.status_code} pro {category_name} strana {page}")
                    break

                data = resp.json()
                api_products = data.get("products", [])
                if not api_products:
                    break

                for p in api_products:
                    tile = p.get("tileData", {})
                    price_wrapper = tile.get("price", {})
                    brand = p.get("brandName", "")

                    # Parsuj cenu — struktura: price.price.current.value = "26,90 Kč"
                    reg_price = None
                    promo_price = None
                    price_obj = price_wrapper.get("price", {})
                    current_val = price_obj.get("current", {}).get("value", "")
                    if current_val:
                        m = re.search(r"([\d\s]+[.,]\d{2})", current_val)
                        if m:
                            reg_price = float(m.group(1).replace(" ", "").replace(",", "."))

                    # Strikethrough = stará cena (promoční cena je current)
                    old_val = price_obj.get("old", {}).get("value", "")
                    if old_val:
                        m = re.search(r"([\d\s]+[.,]\d{2})", old_val)
                        if m:
                            old_price = float(m.group(1).replace(" ", "").replace(",", "."))
                            promo_price = reg_price
                            reg_price = old_price

                    # Obsah a jednotka z názvu
                    title = p.get("title", "")
                    full_name = f"{brand} {title}" if brand else title
                    volume_match = re.search(
                        r"(\d+(?:[.,]\d+)?)\s*(ml|l|g|kg|ks|St)", full_name, re.IGNORECASE
                    )
                    obsah = None
                    jednotka = None
                    if volume_match:
                        obsah = float(volume_match.group(1).replace(",", "."))
                        jednotka = volume_match.group(2).lower()
                        if jednotka == "st":
                            jednotka = "ks"

                    # Cena za jednotku z tileInfos: "140 ks (0,19 Kč za 1 ks)"
                    unit_price = None
                    tile_infos = price_wrapper.get("tileInfos", [])
                    for info in tile_infos:
                        up_match = re.search(r"\(([\d,]+)\s*Kč\s*za", str(info))
                        if up_match:
                            unit_price = float(up_match.group(1).replace(",", "."))
                            break

                    # Privátní značka
                    private_labels = RETAILER_CONFIG["DM"]["private_labels"]
                    is_private = "Ano" if brand in private_labels else "Ne"

                    # EAN
                    gtin = str(p.get("gtin", "")) if p.get("gtin") else None

                    product = ProductData(
                        nazev_vyrobku=full_name,
                        obsah_objem=obsah,
                        merna_jednotka=jednotka,
                        regularni_cena=reg_price,
                        promocni_cena=promo_price,
                        verni_cena=None,
                        oznaceni_akce="Akce" if promo_price else None,
                        kategorie=category_name,
                        podkategorie_1=category_name,
                        privatni_znacka=is_private,
                        ean=gtin,
                        dodavatel=brand,
                        regularni_cena_za_jednotku=unit_price,
                        url_produktu=f"https://www.dm.cz/p{p.get('dan', '')}",
                        datum_scrapingu=now,
                        retailer="DM",
                    )
                    products.append(product)

                total_pages = data.get("totalPages", 0)
                page += 1
                if page >= total_pages:
                    break

                await asyncio.sleep(2)  # DM rate limit ~ 10 req/min

            except Exception as e:
                logger.error(f"  DM API chyba: {e}")
                break

    return products[:max_products]


GLOBUS_PRODUCT_QUERY = """query CategoryProductsQuery($urlSlug: String!, $first: Int, $after: String) {
    category(urlSlug: $urlSlug) {
        name
        products(first: $first, after: $after) {
            totalCount
            edges {
                node {
                    name
                    fullName
                    slug
                    ean
                    description
                    shortDescription
                    brand { name }
                    unit { name }
                    flags { name uuid }
                    price { priceWithVat priceWithoutVat }
                    mainImage { url }
                    categories { name }
                }
            }
            pageInfo {
                hasNextPage
                endCursor
            }
        }
    }
}"""


async def scrape_globus_category(
    slug: str, category_name: str, max_products: int = 100
) -> list[ProductData]:
    """Stáhne produkty z Globus přes GraphQL API."""
    products = []
    now = datetime.now().isoformat(timespec="seconds")
    cursor = None
    page_size = 50

    async with httpx.AsyncClient() as client:
        while len(products) < max_products:
            variables = {"urlSlug": slug, "first": page_size}
            if cursor:
                variables["after"] = cursor

            try:
                resp = await client.post(
                    "https://globusonline.cz/graphql/",
                    json={"query": GLOBUS_PRODUCT_QUERY, "variables": variables},
                    headers={
                        "Content-Type": "application/json",
                        "Accept": "application/json",
                        "User-Agent": get_random_ua(),
                    },
                    timeout=15,
                )
                if resp.status_code != 200:
                    logger.warning(f"  Globus API {resp.status_code} pro {category_name}")
                    break

                data = resp.json()
                cat_data = data.get("data", {}).get("category")
                if not cat_data:
                    break

                prods = cat_data.get("products", {})
                edges = prods.get("edges", [])
                if not edges:
                    break

                for edge in edges:
                    node = edge.get("node", {})
                    name = node.get("fullName", node.get("name", ""))
                    if not name:
                        continue

                    # Cena
                    price = node.get("price", {})
                    price_with_vat = price.get("priceWithVat")
                    reg_price = float(price_with_vat) if price_with_vat else None

                    # Brand
                    brand_data = node.get("brand")
                    brand = brand_data.get("name", "") if brand_data else ""

                    # Kategorie
                    cats = node.get("categories", [])
                    cat_names = [c.get("name", "") for c in cats if c.get("name")]
                    podkat1 = cat_names[1] if len(cat_names) > 1 else None
                    podkat2 = cat_names[2] if len(cat_names) > 2 else None

                    # EAN
                    ean = str(node.get("ean", "")) if node.get("ean") else None

                    # Jednotka
                    unit_data = node.get("unit")
                    unit = unit_data.get("name", "") if unit_data else None

                    # Obsah z názvu
                    vol_match = re.search(
                        r"(\d+(?:[.,]\d+)?)\s*(ml|l|g|kg|ks)", name, re.IGNORECASE
                    )
                    obsah = None
                    mer_jed = unit
                    if vol_match:
                        obsah = float(vol_match.group(1).replace(",", "."))
                        mer_jed = vol_match.group(2).lower()

                    # Privátní značka
                    private_labels = RETAILER_CONFIG["Globus"]["private_labels"]
                    is_private = "Ano" if brand in private_labels else "Ne"

                    # Flags (akce, bio, apod.)
                    flags = node.get("flags", [])
                    flag_names = [f.get("name", "") for f in flags]
                    upozorneni = ", ".join(flag_names) if flag_names else None

                    slug_url = node.get("slug", "")
                    product = ProductData(
                        nazev_vyrobku=name,
                        obsah_objem=obsah,
                        merna_jednotka=mer_jed,
                        regularni_cena=reg_price,
                        kategorie=cat_names[0] if cat_names else category_name,
                        podkategorie_1=podkat1,
                        podkategorie_2=podkat2,
                        privatni_znacka=is_private,
                        ean=ean,
                        upozorneni=upozorneni,
                        dodavatel=brand,
                        url_produktu=f"https://globusonline.cz{slug_url}" if slug_url else None,
                        datum_scrapingu=now,
                        retailer="Globus",
                    )
                    products.append(product)

                page_info = prods.get("pageInfo", {})
                if not page_info.get("hasNextPage"):
                    break
                cursor = page_info.get("endCursor")

                await asyncio.sleep(0.5)

            except Exception as e:
                logger.error(f"  Globus API chyba: {e}")
                break

    return products[:max_products]


# ============================================================================
# SEKCE 6: Claude extrakce — HTML → ProductData (pro Playwright scrapery)
# ============================================================================

EXTRACTION_PROMPT = """Analyzuj následující HTML z e-shopu "{retailer}" a extrahuj VŠECHNY produkty.

Pro každý produkt vrať JSON objekt s těmito poli:
- nazev_vyrobku: plný název
- obsah_objem: číselná hodnota obsahu (jen číslo)
- merna_jednotka: l, ml, g, kg, ks
- regularni_cena: běžná cena (číslo, ne string)
- promocni_cena: akční cena (null pokud není akce)
- verni_cena: cena za věrnostní kartu {loyalty_program} (null pokud není)
- oznaceni_akce: "Akce", "Sleva" atd. (null pokud ne)
- kategorie: "{kategorie}"
- privatni_znacka: "Ano" pokud privátní značka ({private_labels}), jinak "Ne"
- ean: EAN kód (null pokud není)
- dodavatel: výrobce (null pokud není)
- url_produktu: URL produktu (null pokud není)

Vrať POUZE validní JSON pole. Ceny jako čísla (12,90 → 12.90). Žádný markdown.

HTML:
{html}"""


async def extract_products_with_claude(
    llm: ChatAnthropic,
    html: str,
    retailer: str,
    category_name: str,
) -> list[ProductData]:
    """Pošle HTML do Claude a vrátí seznam ProductData."""
    config = RETAILER_CONFIG.get(retailer, {})
    cleaned = clean_html_for_llm(html)

    if len(cleaned.strip()) < 200:
        return []

    prompt = EXTRACTION_PROMPT.format(
        retailer=retailer,
        loyalty_program=config.get("loyalty_program", ""),
        private_labels=", ".join(config.get("private_labels", [])),
        kategorie=category_name,
        html=cleaned,
    )

    try:
        response = await llm.ainvoke([HumanMessage(content=prompt)])
        content = response.content

        # Parsuj JSON
        json_match = re.search(r"```(?:json)?\s*([\s\S]*?)```", content)
        if json_match:
            json_str = json_match.group(1)
        else:
            bracket_start = content.find("[")
            bracket_end = content.rfind("]")
            if bracket_start != -1 and bracket_end != -1:
                json_str = content[bracket_start:bracket_end + 1]
            else:
                logger.warning(f"  Claude nevrátil validní JSON")
                return []

        raw_products = json.loads(json_str)
        if not isinstance(raw_products, list):
            return []

        products = []
        now = datetime.now().isoformat(timespec="seconds")
        for raw in raw_products:
            if not isinstance(raw, dict):
                continue
            name = raw.get("nazev_vyrobku", "")
            if not name:
                continue
            try:
                product = ProductData(
                    nazev_vyrobku=name,
                    obsah_objem=raw.get("obsah_objem"),
                    merna_jednotka=raw.get("merna_jednotka"),
                    regularni_cena=raw.get("regularni_cena"),
                    promocni_cena=raw.get("promocni_cena"),
                    verni_cena=raw.get("verni_cena"),
                    oznaceni_akce=raw.get("oznaceni_akce"),
                    kategorie=raw.get("kategorie", category_name),
                    podkategorie_1=raw.get("podkategorie_1"),
                    podkategorie_2=raw.get("podkategorie_2"),
                    privatni_znacka=raw.get("privatni_znacka", "Ne"),
                    ean=raw.get("ean"),
                    dodavatel=raw.get("dodavatel"),
                    url_produktu=raw.get("url_produktu"),
                    datum_scrapingu=now,
                    retailer=retailer,
                )
                products.append(product)
            except Exception:
                continue
        return products

    except Exception as e:
        logger.error(f"  Chyba Claude extrakce: {e}")
        return []


# ============================================================================
# SEKCE 7: Excel export
# ============================================================================

EXCEL_COLUMNS = [
    "nazev_vyrobku", "obsah_objem", "merna_jednotka",
    "regularni_cena", "promocni_cena", "aktualni_cena",
    "je_v_akci", "sleva_procent", "regularni_cena_za_jednotku",
    "verni_cena", "oznaceni_akce", "kategorie",
    "podkategorie_1", "podkategorie_2", "privatni_znacka",
    "ean", "slozeni", "upozorneni", "dodavatel",
    "url_produktu", "datum_scrapingu", "retailer",
]

EXCEL_HEADERS = [
    "Název výrobku", "Obsah/Objem", "Měrná jednotka",
    "Regulérní cena", "Promoční cena", "Aktuální cena",
    "Je v akci", "Sleva %", "Cena za jednotku",
    "Věrnostní cena", "Označení akce", "Kategorie",
    "Podkategorie 1", "Podkategorie 2", "Privátní značka",
    "EAN", "Složení", "Upozornění", "Dodavatel",
    "URL produktu", "Datum scrapingu", "Retailer",
]

PRICE_COL_INDICES = {4, 5, 6, 9, 10}  # 1-indexed


def export_to_excel(retailer: str, products: list[ProductData]) -> str:
    """Exportuje produkty do formátovaného Excel souboru."""
    os.makedirs("output", exist_ok=True)
    date_str = datetime.now().strftime("%Y-%m-%d")
    filename = f"output/{retailer.lower()}_{date_str}.xlsx"

    wb = Workbook()
    ws = wb.active
    ws.title = retailer

    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
    promo_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    loyalty_fill = PatternFill(start_color="BDD7EE", end_color="BDD7EE", fill_type="solid")

    for col_idx, header in enumerate(EXCEL_HEADERS, 1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", wrap_text=True)

    for row_idx, product in enumerate(products, 2):
        data = product.model_dump()
        for col_idx, field in enumerate(EXCEL_COLUMNS, 1):
            value = data.get(field)
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            if col_idx in PRICE_COL_INDICES and value is not None:
                cell.number_format = '#,##0.00'
            if col_idx == 5 and value is not None:
                cell.fill = promo_fill
            if col_idx == 10 and value is not None:
                cell.fill = loyalty_fill

    for col_idx in range(1, len(EXCEL_COLUMNS) + 1):
        max_length = len(EXCEL_HEADERS[col_idx - 1])
        for row in ws.iter_rows(min_row=2, max_row=min(ws.max_row, 50), min_col=col_idx, max_col=col_idx):
            for cell in row:
                if cell.value:
                    max_length = max(max_length, min(len(str(cell.value)), 50))
        col_letter = ws.cell(row=1, column=col_idx).column_letter
        ws.column_dimensions[col_letter].width = max_length + 3

    ws.freeze_panes = "A2"
    wb.save(filename)
    return filename


# ============================================================================
# SEKCE 8: LangGraph state
# ============================================================================


class AgentState(TypedDict):
    retailers_to_process: list[str]
    current_retailer: str
    current_retailer_index: int
    all_products: list[dict]  # per-retailer products (reset each cycle)
    export_paths: Annotated[list, operator.add]
    total_errors: int
    start_time: float
    logs: Annotated[list, operator.add]


# ============================================================================
# SEKCE 9: LangGraph node funkce
# ============================================================================


async def plan_node(state: AgentState) -> dict:
    """Vybere dalšího retailera."""
    idx = state["current_retailer_index"]
    retailers = state["retailers_to_process"]

    if idx >= len(retailers):
        return {"logs": ["Všichni retaileři zpracováni."]}

    retailer = retailers[idx]
    logger.info(f"\n{'='*60}")
    logger.info(f"[{retailer}] Zahajuji scraping")
    logger.info(f"{'='*60}")

    return {
        "current_retailer": retailer,
        "all_products": [],
        "logs": [f"[{retailer}] Start"],
    }


async def scrape_node(state: AgentState) -> dict:
    """Stáhne produkty z aktuálního retailera — API nebo Playwright."""
    retailer = state["current_retailer"]
    config = RETAILER_CONFIG.get(retailer, {})
    method = config.get("method", "playwright")
    errors = state.get("total_errors", 0)
    all_products: list[ProductData] = []

    per_category_limit = MAX_PRODUCTS_PER_RETAILER // max(len(config.get("categories", {})), 1)

    if method == "api" and retailer == "DM":
        # DM — přímé REST API
        for cat_id, cat_name in config["categories"].items():
            logger.info(f"[DM] API scraping: {cat_name}")
            try:
                products = await scrape_dm_category(cat_id, cat_name, per_category_limit)
                all_products.extend(products)
                logger.info(f"  → {len(products)} produktů")
            except Exception as e:
                errors += 1
                logger.error(f"  → Chyba: {e}")
            await asyncio.sleep(1)

    elif method == "graphql" and retailer == "Globus":
        # Globus — GraphQL API
        for slug, cat_name in config["categories"].items():
            logger.info(f"[Globus] GraphQL scraping: {cat_name}")
            try:
                products = await scrape_globus_category(slug, cat_name, per_category_limit)
                all_products.extend(products)
                logger.info(f"  → {len(products)} produktů")
            except Exception as e:
                errors += 1
                logger.error(f"  → Chyba: {e}")
            await asyncio.sleep(1)

    elif method == "playwright":
        # Playwright scraping — stáhni HTML, extrahuj přes Claude
        llm = ChatAnthropic(model=MODEL, temperature=0, max_tokens=4096)
        base_url = config.get("base_url", "")

        for path, cat_name in config.get("categories", {}).items():
            url = f"{base_url}{path}" if not path.startswith("http") else path
            logger.info(f"[{retailer}] Playwright scraping: {cat_name} ({url})")

            await throttle()
            html = await fetch_page_playwright(url)

            if html and len(html) > 500:
                logger.info(f"  HTML staženo: {len(html)} znaků")
                try:
                    products = await extract_products_with_claude(
                        llm, html, retailer, cat_name
                    )
                    all_products.extend(products)
                    logger.info(f"  → {len(products)} produktů extrahováno Claude")
                except Exception as e:
                    errors += 1
                    logger.error(f"  → Chyba Claude extrakce: {e}")
            else:
                errors += 1
                logger.warning(f"  Stránka se nepodařila stáhnout nebo je prázdná")

    logger.info(f"[{retailer}] Celkem: {len(all_products)} produktů")

    return {
        "all_products": [p.model_dump() for p in all_products],
        "total_errors": errors,
        "logs": [f"[{retailer}] Scraping: {len(all_products)} produktů"],
    }


async def validate_node(state: AgentState) -> dict:
    """Validuje a deduplikuje produkty."""
    retailer = state["current_retailer"]
    raw_products = state.get("all_products", [])

    validated = []
    seen = set()
    duplicates = 0
    invalid = 0

    for raw in raw_products:
        name = raw.get("nazev_vyrobku", "")
        if not name:
            invalid += 1
            continue

        dedup_key = (name.lower().strip(), raw.get("ean", ""))
        if dedup_key in seen:
            duplicates += 1
            continue
        seen.add(dedup_key)

        try:
            product = ProductData(**raw)
            validated.append(product.model_dump())
        except Exception:
            invalid += 1

    logger.info(
        f"[{retailer}] Validace: {len(validated)} ok, {duplicates} dup, {invalid} err"
    )

    return {
        "all_products": validated,
        "logs": [f"[{retailer}] Validace: {len(validated)} ok"],
    }


async def export_node(state: AgentState) -> dict:
    """Exportuje produkty do Excel."""
    retailer = state["current_retailer"]
    products_data = state.get("all_products", [])
    products = [ProductData(**p) for p in products_data]

    if products:
        filepath = export_to_excel(retailer, products)
        logger.info(f"[{retailer}] Export: {len(products)} produktů → {filepath}")
        new_paths = [filepath]
    else:
        logger.warning(f"[{retailer}] Žádné produkty k exportu")
        new_paths = []

    next_idx = state["current_retailer_index"] + 1

    return {
        "current_retailer_index": next_idx,
        "export_paths": new_paths,
        "logs": [f"[{retailer}] Export: {len(products)} produktů"],
    }


async def summary_node(state: AgentState) -> dict:
    """Vypíše závěrečný souhrn."""
    elapsed = time.time() - state["start_time"]
    paths = state.get("export_paths", [])
    errors = state.get("total_errors", 0)

    logger.info(f"\n{'='*60}")
    logger.info("SCRAPING DOKONČEN — SOUHRN")
    logger.info(f"{'='*60}")
    logger.info(f"Doba běhu: {elapsed:.1f}s")
    logger.info(f"Celkem chyb: {errors}")
    logger.info("Exportované soubory:")
    for p in paths:
        logger.info(f"  → {p}")
    logger.info(f"{'='*60}")

    return {"logs": [f"Souhrn: {len(paths)} souborů, {errors} chyb, {elapsed:.1f}s"]}


# ============================================================================
# SEKCE 10: Konstrukce LangGraph grafu
# ============================================================================


def route_after_plan(state: AgentState) -> Literal["scrape", "summary"]:
    if state["current_retailer_index"] >= len(state["retailers_to_process"]):
        return "summary"
    return "scrape"


def after_export(state: AgentState) -> Literal["plan", "summary"]:
    if state["current_retailer_index"] < len(state["retailers_to_process"]):
        return "plan"
    return "summary"


def build_graph():
    """Sestaví LangGraph graf: plan → scrape → validate → export → (loop)."""
    builder = StateGraph(AgentState)

    builder.add_node("plan", plan_node)
    builder.add_node("scrape", scrape_node)
    builder.add_node("validate", validate_node)
    builder.add_node("export", export_node)
    builder.add_node("summary", summary_node)

    builder.add_edge(START, "plan")
    builder.add_conditional_edges("plan", route_after_plan, {"scrape": "scrape", "summary": "summary"})
    builder.add_edge("scrape", "validate")
    builder.add_edge("validate", "export")
    builder.add_conditional_edges("export", after_export, {"plan": "plan", "summary": "summary"})
    builder.add_edge("summary", END)

    return builder.compile()


# ============================================================================
# SEKCE 11: Main entrypoint
# ============================================================================


async def main():
    """Hlavní funkce — spustí LangGraph scraping agenta."""
    api_key = os.getenv("ANTHROPIC_API_KEY")
    if not api_key:
        logger.error("ANTHROPIC_API_KEY není nastavený! Vytvoř .env soubor.")
        return

    os.makedirs("output", exist_ok=True)

    logger.info("=" * 60)
    logger.info("RETAIL PRICE SCRAPING AGENT")
    logger.info(f"Model: {MODEL}")
    logger.info(f"Playwright: {'dostupný' if PLAYWRIGHT_AVAILABLE else 'NEDOSTUPNÝ'}")
    logger.info(f"Max produktů/retailer: {MAX_PRODUCTS_PER_RETAILER}")
    logger.info(f"Retaileři: {', '.join(RETAILER_CONFIG.keys())}")
    logger.info("=" * 60)

    graph = build_graph()

    initial_state: AgentState = {
        "retailers_to_process": list(RETAILER_CONFIG.keys()),
        "current_retailer": "",
        "current_retailer_index": 0,
        "all_products": [],
        "export_paths": [],
        "total_errors": 0,
        "start_time": time.time(),
        "logs": [],
    }

    await graph.ainvoke(initial_state)
    logger.info("\nHotovo!")


if __name__ == "__main__":
    asyncio.run(main())
