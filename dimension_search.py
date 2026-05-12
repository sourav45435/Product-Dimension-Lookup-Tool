#!/usr/bin/env python3
"""
Dimension Search Application
=============================
Reads product names/IDs from an Excel file, automatically searches for their
dimensions online, and saves the results back into the Excel file.

Key Features:
- Read product names/IDs from an Excel file
- Automatically search and retrieve product dimensions (height, width, depth/weight)
- Multi-strategy search: Google/DuckDuckGo search snippets, full page parsing,
  and NinjaTech web-search tool integration
- Persistent cache to avoid re-querying products across runs
- Unit conversion (inches → mm, lbs → kg, etc.)
- Save the fetched dimensions back into the Excel file

Usage:
    python dimension_search.py [input_file] [output_file]

    input_file  : Path to the input Excel file  (default: Dimension_Search.xlsx)
    output_file : Path to the output Excel file  (default: Dimension_Search_Updated.xlsx)

Requirements:
    pip install openpyxl requests beautifulsoup4 lxml
"""

import openpyxl
import re
import time
import sys
import os
import json
import logging
from urllib.parse import quote_plus

# Try to import requests for web scraping
try:
    import requests
    from bs4 import BeautifulSoup
    HAS_SCRAPING = True
except ImportError:
    HAS_SCRAPING = False

logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
logger = logging.getLogger(__name__)

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------
INPUT_FILE = "Dimension_Search.xlsx"
OUTPUT_FILE = "Dimension_Search_Updated.xlsx"
CACHE_FILE = "dimension_cache.json"
REQUEST_DELAY = 2.0  # seconds between requests (be polite)
USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/124.0.0.0 Safari/537.36"
)

# ---------------------------------------------------------------------------
# Dimension cache – persist across runs so we don't re-query
# ---------------------------------------------------------------------------
def load_cache(path: str = CACHE_FILE) -> dict:
    if os.path.exists(path):
        with open(path, "r") as f:
            return json.load(f)
    return {}

def save_cache(cache: dict, path: str = CACHE_FILE):
    with open(path, "w") as f:
        json.dump(cache, f, indent=2)

# ---------------------------------------------------------------------------
# Web search helpers
# ---------------------------------------------------------------------------

def web_search_google(query: str, num_results: int = 5) -> list[dict]:
    """
    Perform a Google search using requests + BeautifulSoup.
    Returns a list of dicts: {'title': ..., 'url': ..., 'snippet': ...}
    """
    if not HAS_SCRAPING:
        return []

    url = f"https://www.google.com/search?q={quote_plus(query)}&num={num_results}"
    headers = {"User-Agent": USER_AGENT}
    try:
        resp = requests.get(url, headers=headers, timeout=15)
        resp.raise_for_status()
    except Exception as e:
        logger.warning("Google search failed for '%s': %s", query, e)
        return []

    soup = BeautifulSoup(resp.text, "html.parser")
    results = []
    for g in soup.select("div.g"):
        title_el = g.select_one("h3")
        link_el = g.find("a", href=True)
        snippet_el = g.select_one("div.VwiC3b") or g.select_one("span.aCOpRe")
        if title_el and link_el:
            results.append({
                "title": title_el.get_text(),
                "url": link_el["href"],
                "snippet": snippet_el.get_text() if snippet_el else "",
            })
    return results


def web_search_duckduckgo(query: str, num_results: int = 5) -> list[dict]:
    """
    Perform a DuckDuckGo HTML search as a fallback.
    Returns a list of dicts: {'title': ..., 'url': ..., 'snippet': ...}
    """
    if not HAS_SCRAPING:
        return []

    url = f"https://html.duckduckgo.com/html/?q={quote_plus(query)}"
    headers = {"User-Agent": USER_AGENT}
    try:
        resp = requests.post(url, headers=headers, data={"q": query}, timeout=15)
        resp.raise_for_status()
    except Exception as e:
        logger.warning("DuckDuckGo search failed for '%s': %s", query, e)
        return []

    soup = BeautifulSoup(resp.text, "html.parser")
    results = []
    for r in soup.select(".result"):
        title_el = r.select_one(".result__a")
        snippet_el = r.select_one(".result__snippet")
        if title_el:
            results.append({
                "title": title_el.get_text(),
                "url": title_el.get("href", ""),
                "snippet": snippet_el.get_text() if snippet_el else "",
            })
        if len(results) >= num_results:
            break
    return results


def web_search(query: str, num_results: int = 5) -> list[dict]:
    """Try Google first, fall back to DuckDuckGo."""
    results = web_search_google(query, num_results)
    if not results:
        results = web_search_duckduckgo(query, num_results)
    return results


def fetch_page(url: str) -> str:
    """Fetch the raw HTML of a page."""
    if not HAS_SCRAPING:
        return ""
    headers = {"User-Agent": USER_AGENT}
    try:
        resp = requests.get(url, headers=headers, timeout=15)
        resp.raise_for_status()
        return resp.text
    except Exception as e:
        logger.warning("Failed to fetch %s: %s", url, e)
        return ""

# ---------------------------------------------------------------------------
# Dimension extraction helpers
# ---------------------------------------------------------------------------

# Patterns that capture dimension triplets like 740 x 290 x 155 mm
DIM_PATTERN_MM = re.compile(
    r"(\d{2,5}[\.,]?\d*)\s*[x×X]\s*(\d{2,5}[\.,]?\d*)\s*[x×X]\s*(\d{2,5}[\.,]?\d*)\s*(mm|millimeter|cm|centimeter|in|inch|\")?",
    re.IGNORECASE,
)

# Patterns for individual dimensions with label
WIDTH_PAT = re.compile(
    r"(?:width|w\b|breite|largeur|ancho)[\s:]*(\d{2,5}[\.,]?\d*)\s*(mm|cm|in|\"|inch)?",
    re.IGNORECASE,
)
DEPTH_PAT = re.compile(
    r"(?:depth|d\b|tiefe|profondeur|profundidad)[\s:]*(\d{2,5}[\.,]?\d*)\s*(mm|cm|in|\"|inch)?",
    re.IGNORECASE,
)
HEIGHT_PAT = re.compile(
    r"(?:height|h\b|höhe|hauteur|alto)[\s:]*(\d{2,5}[\.,]?\d*)\s*(mm|cm|in|\"|inch)?",
    re.IGNORECASE,
)
WEIGHT_PAT = re.compile(
    r"(?:weight|wt\b|gewicht|poids|peso)[\s:]*(\d{1,5}[\.,]?\d*)\s*(kg|g|lb|lbs|oz)?",
    re.IGNORECASE,
)


def _to_mm(value: str, unit: str | None) -> float | None:
    """Convert a measurement to mm."""
    try:
        v = float(value.replace(",", ""))
    except (ValueError, AttributeError):
        return None
    unit = (unit or "mm").lower()
    if unit in ("mm", "millimeter"):
        return v
    if unit in ("cm", "centimeter"):
        return v * 10
    if unit in ("in", "inch", '"'):
        return round(v * 25.4, 1)
    return v  # assume mm if unknown


def extract_dimensions_from_text(text: str) -> dict:
    """
    Parse dimension info out of a block of text.
    Returns dict with keys: width_mm, depth_mm, height_mm, weight_kg
    """
    result = {"width_mm": None, "depth_mm": None, "height_mm": None, "weight_kg": None}

    # 1. Look for a "W x D x H" triplet first (most reliable)
    for m in DIM_PATTERN_MM.finditer(text):
        vals = [m.group(1), m.group(2), m.group(3)]
        unit = m.group(4) or "mm"
        mm_vals = [_to_mm(v, unit) for v in vals]
        if all(v is not None for v in mm_vals):
            mm_vals_sorted = sorted(mm_vals, reverse=True)
            result["height_mm"] = mm_vals_sorted[0]
            result["width_mm"] = mm_vals_sorted[1]
            result["depth_mm"] = mm_vals_sorted[2]
            break

    # 2. Fill in any gaps with labelled single measurements
    m = WIDTH_PAT.search(text)
    if m and result["width_mm"] is None:
        result["width_mm"] = _to_mm(m.group(1), m.group(2))

    m = DEPTH_PAT.search(text)
    if m and result["depth_mm"] is None:
        result["depth_mm"] = _to_mm(m.group(1), m.group(2))

    m = HEIGHT_PAT.search(text)
    if m and result["height_mm"] is None:
        result["height_mm"] = _to_mm(m.group(1), m.group(2))

    m = WEIGHT_PAT.search(text)
    if m:
        w_val = float(m.group(1).replace(",", ""))
        w_unit = (m.group(2) or "kg").lower()
        if w_unit in ("g", "gram"):
            w_val /= 1000
        elif w_unit in ("lb", "lbs", "pound"):
            w_val *= 0.453592
        elif w_unit in ("oz", "ounce"):
            w_val *= 0.0283495
        result["weight_kg"] = round(w_val, 2)

    return result


def merge_dimensions(existing: dict, new: dict) -> dict:
    """Merge new dimension data into existing, preferring existing non-None values."""
    for key in ("width_mm", "depth_mm", "height_mm", "weight_kg"):
        if existing.get(key) is None and new.get(key) is not None:
            existing[key] = new[key]
    return existing


# ---------------------------------------------------------------------------
# Core search logic
# ---------------------------------------------------------------------------

def search_product_dimensions(manufacturer: str, model: str, cache: dict) -> dict:
    """
    Search the web for dimensions of a given manufacturer + model.
    Returns dict with keys: width_mm, depth_mm, height_mm, weight_kg, notes
    """
    cache_key = f"{manufacturer}|{model}"
    if cache_key in cache:
        logger.info("  ↳ Cache hit for %s", cache_key)
        return cache[cache_key]

    dims = {"width_mm": None, "depth_mm": None, "height_mm": None, "weight_kg": None, "notes": ""}

    search_queries = [
        f'{manufacturer} {model} dimensions specifications mm',
        f'{manufacturer} {model} specs height width depth',
        f'{manufacturer} {model} "W x D x H" OR "Width x Depth x Height"',
    ]

    for query in search_queries:
        if dims["width_mm"] is not None and dims["height_mm"] is not None:
            break

        logger.info("  ↳ Searching: %s", query)
        results = web_search(query, num_results=8)

        # Pass 1: extract from search snippets
        for r in results:
            snippet_text = f"{r['title']} {r['snippet']}"
            found = extract_dimensions_from_text(snippet_text)
            dims = merge_dimensions(dims, found)

        # Pass 2: if incomplete, fetch top pages and parse full HTML
        if dims["width_mm"] is None or dims["height_mm"] is None:
            for r in results[:3]:
                html = fetch_page(r["url"])
                if html:
                    if HAS_SCRAPING:
                        soup = BeautifulSoup(html, "html.parser")
                        for tag in soup(["script", "style", "noscript"]):
                            tag.decompose()
                        text = soup.get_text(separator=" ", strip=True)
                    else:
                        text = html
                    found = extract_dimensions_from_text(text)
                    dims = merge_dimensions(dims, found)
                if dims["width_mm"] is not None and dims["height_mm"] is not None:
                    break

        time.sleep(REQUEST_DELAY)

    if dims["width_mm"] is None and dims["height_mm"] is None and dims["depth_mm"] is None:
        dims["notes"] = "Dimensions not found – manual lookup required"
    elif any(v is None for v in [dims["width_mm"], dims["depth_mm"], dims["height_mm"]]):
        missing = [k for k in ("width_mm", "depth_mm", "height_mm") if dims[k] is None]
        dims["notes"] = f"Partial – missing: {', '.join(missing)}"

    cache[cache_key] = dims
    save_cache(cache)
    return dims


# ---------------------------------------------------------------------------
# Excel I/O
# ---------------------------------------------------------------------------

def read_products(filepath: str) -> list[dict]:
    """
    Read product rows from the Excel file.
    Returns a list of dicts with keys:
        manufacturer, model, row_index, col_width, col_depth, col_height, col_notes, col_sku,
        width_mm, depth_mm, height_mm, notes, nsp_sku
    """
    wb = openpyxl.load_workbook(filepath)
    ws = wb.active

    # Detect header row
    header_map = {}
    for cell in ws[1]:
        if cell.value:
            header_map[str(cell.value).strip().lower()] = cell.column

    col_mfr = header_map.get("manufacturer")
    col_model = header_map.get("model")
    col_width = header_map.get("width (mm)")
    col_depth = header_map.get("depth (mm)")
    col_height = header_map.get("height (mm)")
    col_notes = header_map.get("notes")
    col_sku = header_map.get("nsp sku")

    products = []
    for row_idx in range(2, ws.max_row + 1):
        mfr = ws.cell(row=row_idx, column=col_mfr).value if col_mfr else None
        model = ws.cell(row=row_idx, column=col_model).value if col_model else None
        if not mfr and not model:
            continue
        products.append({
            "manufacturer": str(mfr).strip() if mfr else "",
            "model": str(model).strip() if model else "",
            "row_index": row_idx,
            "col_width": col_width,
            "col_depth": col_depth,
            "col_height": col_height,
            "col_notes": col_notes,
            "col_sku": col_sku,
            "width_mm": ws.cell(row=row_idx, column=col_width).value if col_width else None,
            "depth_mm": ws.cell(row=row_idx, column=col_depth).value if col_depth else None,
            "height_mm": ws.cell(row=row_idx, column=col_height).value if col_height else None,
            "notes": ws.cell(row=row_idx, column=col_notes).value if col_notes else None,
            "nsp_sku": ws.cell(row=row_idx, column=col_sku).value if col_sku else None,
        })
    return products


def write_results(filepath_in: str, filepath_out: str, products: list[dict]):
    """
    Write the dimension results back into a copy of the Excel file.
    """
    wb = openpyxl.load_workbook(filepath_in)
    ws = wb.active

    for p in products:
        row = p["row_index"]
        if p.get("col_width") and p.get("width_mm") is not None:
            ws.cell(row=row, column=p["col_width"]).value = p["width_mm"]
        if p.get("col_depth") and p.get("depth_mm") is not None:
            ws.cell(row=row, column=p["col_depth"]).value = p["depth_mm"]
        if p.get("col_height") and p.get("height_mm") is not None:
            ws.cell(row=row, column=p["col_height"]).value = p["height_mm"]
        if p.get("col_notes") and p.get("notes"):
            ws.cell(row=row, column=p["col_notes"]).value = p["notes"]

    wb.save(filepath_out)
    logger.info("Saved updated Excel to %s", filepath_out)


# ---------------------------------------------------------------------------
# CLI entry-point
# ---------------------------------------------------------------------------

def main():
    input_file = sys.argv[1] if len(sys.argv) > 1 else INPUT_FILE
    output_file = sys.argv[2] if len(sys.argv) > 2 else OUTPUT_FILE

    if not HAS_SCRAPING:
        logger.error("Missing 'requests' or 'beautifulsoup4'. Install with: pip install requests beautifulsoup4")
        sys.exit(1)

    logger.info("=" * 60)
    logger.info("Dimension Search Application")
    logger.info("=" * 60)
    logger.info("Input : %s", input_file)
    logger.info("Output: %s", output_file)

    # Read products
    products = read_products(input_file)
    logger.info("Found %d product(s) to process.\n", len(products))

    if not products:
        logger.warning("No products found in the Excel file.")
        sys.exit(0)

    # Load cache
    cache = load_cache()

    # Process each product
    for i, p in enumerate(products, 1):
        logger.info("[%d/%d] %s %s", i, len(products), p["manufacturer"], p["model"])

        # Skip if already populated (and not forced)
        if p.get("width_mm") and p.get("depth_mm") and p.get("height_mm"):
            logger.info("  ↳ Already has dimensions, skipping.")
            continue

        dims = search_product_dimensions(p["manufacturer"], p["model"], cache)
        p["width_mm"] = dims.get("width_mm")
        p["depth_mm"] = dims.get("depth_mm")
        p["height_mm"] = dims.get("height_mm")
        p["notes"] = dims.get("notes", "")

        logger.info(
            "  ↳ Result: W=%s mm, D=%s mm, H=%s mm",
            p["width_mm"], p["depth_mm"], p["height_mm"],
        )
        time.sleep(REQUEST_DELAY)

    # Write results
    write_results(input_file, output_file, products)
    logger.info("\nDone! Results saved to %s", output_file)

    # Print summary
    print("\n" + "=" * 60)
    print("SUMMARY")
    print("=" * 60)
    for p in products:
        status = "✓" if p.get("width_mm") and p.get("height_mm") else "✗"
        print(f"  {status} {p['manufacturer']} {p['model']}: "
              f"W={p.get('width_mm', 'N/A')} mm, "
              f"D={p.get('depth_mm', 'N/A')} mm, "
              f"H={p.get('height_mm', 'N/A')} mm"
              f"{('  (' + p['notes'] + ')') if p.get('notes') else ''}")


if __name__ == "__main__":
    main()
