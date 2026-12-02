#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Meesho Price Tracker
--------------------
Ek Meesho supplier store (apna ya competitor) ke SAARE catalog SKUs ki price track karta hai.
Har run par Excel me us din ka naya "Sell <date>" column add hota hai, taaki day-over-day
comparison aasani se ho jaye. PID (numeric product id) slug se derive hota hai.

Kaise kaam karta hai:
  1. Playwright (headless Chrome) se store page khulta hai -> JS chalta hai -> Meesho ka
     internal feed API (/api/v1/meri-shop/feed) call hota hai.
  2. Us feed response ko hum capture kar lete hain (payload banane ki zarurat nahi).
  3. Har product ka PID = base36(slug), naam, selling price, MRP, discount, rating, reviews,
     catalog_id aur product link nikaalte hain.
  4. Excel (ek file per store) update: aaj ka selling-price column add, latest fields refresh,
     naye SKU add, aur last 2 dino ka Delta (change) + Delta% compute.

Run:
    python meesho_price_tracker.py

Pehli baar setup (ek hi baar):
    pip install playwright openpyxl
    python -m playwright install chromium

Har store ke liye alag file banegi: data/price_<handle>.xlsx
Competitor track karne ke liye neeche STORES list me unka handle add kar do.
"""

import re
import sys
import json
import datetime as dt
from pathlib import Path

# ----------------------------------------------------------------------------
# CONFIG  -- yahan apne aur competitor stores ke handle daalo
# ----------------------------------------------------------------------------
STORES = [
    # handle = meesho.com/<handle> wala part.  label = sheet/file me dikhane ke liye naam.
    {"handle": "AMOURHYGIENEPRIVATELIMITED", "label": "Amour Hygiene (Own)"},
    {"handle": "AmourGurgaon",               "label": "Amour Gurgaon (Own)"},
    # --- competitors (example; apne competitors ke handle daalo) ---
    # {"handle": "SomeCompetitorHandle",      "label": "Competitor 1"},
]

OUT_DIR = Path("data")           # output Excel yahan banegi
HEADLESS = True                  # debug karna ho to False kar do (browser dikhega)
ENUMERATE_VARIANTS = True        # True = ek catalog ke andar ke SAARE listings (+N More) nikaalo
                                 #        (har ek alag PID+price). Feed me nested na mile to
                                 #        har catalog ka page khol ke __NEXT_DATA__ se nikaalega.
PAGE_SIZE = 20                   # Meesho store page par ~20 products
MAX_PAGES = 30                   # safety cap
TODAY = dt.date.today().isoformat()   # e.g. 2026-12-02

# Fixed (descriptive) columns -- inke baad dated "Sell <date>" columns lagte jaate hain
STATIC_COLS = ["PID", "Catalog ID", "Catalog Name", "Category", "MRP", "Disc%",
               "Rating", "Ratings/Reviews", "Product Link"]

# ----------------------------------------------------------------------------
# Helpers
# ----------------------------------------------------------------------------
def slug_to_pid(slug: str):
    """Meesho slug (base36) -> numeric product id (PID). e.g. '5sc5j6' -> 349927170"""
    try:
        return int(slug.lower(), 36)
    except Exception:
        return None

def _first(d: dict, keys, default=None):
    """dict me se pehli jo key mile uski value (nested bhi handle)."""
    for k in keys:
        if isinstance(d, dict) and k in d and d[k] not in (None, ""):
            return d[k]
    return default

def category_from_name(name: str) -> str:
    n = (name or "").lower()
    if "wipe" in n:
        return "Baby Wipes"
    if "baby" in n:
        return "Baby Diapers"
    if "adult" in n:
        return "Adult Diapers"
    return "Other"

def parse_product(p: dict) -> dict:
    """Feed JSON ke ek product object se saare fields nikaalo (defensive)."""
    # slug: product_url ya slug field se
    url = _first(p, ["product_url", "url", "slug", "deeplink"], "") or ""
    m = re.search(r"/p/([0-9a-zA-Z]+)", str(url))
    slug = m.group(1) if m else _first(p, ["slug"], "")
    pid = slug_to_pid(slug) if slug else _first(p, ["id", "product_id", "single_product_id"])

    name = _first(p, ["name", "catalog_name", "product_name", "title"], "")
    selling = _first(p, ["min_product_price", "price", "discounted_price",
                         "final_price", "offer_price", "product_price"])
    mrp = _first(p, ["original_price", "mrp", "market_price", "list_price", "full_price"])

    # rating / reviews kabhi nested hote hain
    rating = _first(p, ["rating", "average_rating", "avg_rating", "product_rating"])
    if isinstance(rating, dict):
        rating = _first(rating, ["rating", "average", "value"])
    reviews = _first(p, ["num_ratings", "rating_count", "num_reviews",
                         "review_count", "catalog_ratings_count"])

    catalog_id = _first(p, ["catalog_id", "collection_id", "cid"])

    # discount: field se ya compute
    disc = _first(p, ["discount", "discount_percent", "discount_percentage"])
    try:
        if (disc in (None, "")) and mrp and selling and float(mrp) > 0:
            disc = round((float(mrp) - float(selling)) / float(mrp) * 100)
    except Exception:
        pass

    link = str(url)
    if link.startswith("/"):
        link = "https://www.meesho.com" + link
    link = link.split("?")[0]

    return {
        "PID": pid,
        "slug": slug,
        "Catalog ID": catalog_id,
        "Catalog Name": name,
        "Category": category_from_name(name),
        "MRP": _num(mrp),
        "Disc%": _num(disc),
        "Rating": _num(rating),
        "Ratings/Reviews": _num(reviews),
        "Product Link": link,
        "selling": _num(selling),
    }

MEMBER_KEYS = ("products", "product_list", "catalog_products", "sub_products",
               "variations", "variants", "child_products", "sku_list", "spUnits")
def _members(catalog):
    """Ek catalog ke andar ke saare member/variant listings (har ek alag PID+price).
    Feed me nested list mile to wahi return karo; warna catalog ko hi ek product maan lo."""
    if isinstance(catalog, dict):
        for k in MEMBER_KEYS:
            v = catalog.get(k)
            if isinstance(v, list) and v and isinstance(v[0], dict):
                return v
    return [catalog]

def _num(v):
    if v in (None, ""):
        return None
    if isinstance(v, (int, float)):
        return v
    s = re.sub(r"[^\d.]", "", str(v))
    try:
        return float(s) if "." in s else int(s)
    except Exception:
        return None

# ----------------------------------------------------------------------------
# Scrape ek store ka poora catalog (feed API capture via Playwright)
# ----------------------------------------------------------------------------
def _walk_products(node, out):
    """__NEXT_DATA__ me se saare product-jaise dicts (price + slug/id wale) collect karo."""
    if isinstance(node, dict):
        has_price = any(k in node for k in ("price", "min_product_price",
                                            "discounted_price", "original_price", "mrp"))
        has_ref = any(k in node for k in ("slug", "product_url", "id", "product_id"))
        if has_price and has_ref:
            out.append(node)
        for v in node.values():
            _walk_products(v, out)
    elif isinstance(node, list):
        for v in node:
            _walk_products(v, out)

def enumerate_variants_via_page(page, cat):
    """Ek catalog ka product page khol ke __NEXT_DATA__ se uske saare member listings
    (same catalog_id) nikaalo. Yeh tab chalta hai jab feed me members nested na hon."""
    base = parse_product(cat)
    slug = base.get("slug")
    cid = base.get("Catalog ID")
    if not slug:
        return None
    try:
        page.goto(f"https://www.meesho.com/x/p/{slug}", wait_until="networkidle", timeout=45000)
        page.wait_for_timeout(1000)
        data = page.evaluate("() => window.__NEXT_DATA__ || null")
    except Exception:
        return None
    if not data:
        return None
    found = []
    _walk_products(data, found)
    # same catalog ke members chhaanto (catalog_id match); na mile to sabhi same-prefix slug wale
    members = []
    seen = set()
    for p in found:
        pcid = _first(p, ["catalog_id", "collection_id", "cid"])
        purl = str(_first(p, ["product_url", "url", "slug"], "") or "")
        m = re.search(r"/p/([0-9a-zA-Z]+)", purl) or re.match(r"^([0-9a-zA-Z]+)$", purl)
        pslug = (m.group(1) if m else _first(p, ["slug"], "")) or ""
        same = False
        if cid and pcid and str(pcid) == str(cid):
            same = True
        elif pslug and slug and pslug[:5] == slug[:5]:   # same batch prefix (fallback)
            same = True
        if same and pslug and pslug not in seen:
            seen.add(pslug)
            members.append(p)
    return members or None

def scrape_store(handle: str):
    from playwright.sync_api import sync_playwright

    captured = []          # feed responses (raw product lists)
    seen_keys_printed = {"done": False}

    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=HEADLESS)
        ctx = browser.new_context(
            user_agent=("Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                        "AppleWebKit/537.36 (KHTML, like Gecko) "
                        "Chrome/124.0 Safari/537.36"),
            viewport={"width": 1366, "height": 900},
            locale="en-IN",
        )
        page = ctx.new_page()

        def on_response(resp):
            try:
                if "meri-shop/feed" in resp.url and resp.status == 200:
                    data = resp.json()
                    captured.append(data)
            except Exception:
                pass

        page.on("response", on_response)

        all_products = {}
        for pg in range(1, MAX_PAGES + 1):
            captured.clear()
            url = f"https://www.meesho.com/{handle}?ms=2&page={pg}"
            try:
                page.goto(url, wait_until="networkidle", timeout=45000)
            except Exception:
                page.wait_for_timeout(3000)
            page.wait_for_timeout(1500)

            # feed response se product list nikaalo (structure defensive)
            page_products = []
            for data in captured:
                prods = _extract_product_list(data)
                if prods:
                    page_products.extend(prods)

            if not page_products:
                # koi product nahi mila -> pages khatm
                break

            if not seen_keys_printed["done"] and page_products:
                print(f"  [debug] catalog object fields: {sorted(page_products[0].keys())}")
                mem = _members(page_products[0])
                print(f"  [debug] members in first catalog: {len(mem)}")
                if mem and isinstance(mem[0], dict) and mem[0] is not page_products[0]:
                    print(f"  [debug] member fields: {sorted(mem[0].keys())}")
                else:
                    print("  [debug] NOTE: feed me nested members nahi mile -> "
                          "ENUMERATE_VARIANTS=True rakho (per-catalog page khulega).")
                seen_keys_printed["done"] = True

            new_count = 0
            for cat in page_products:
                members = _members(cat)
                # agar feed me members nested nahi hain aur variant chahiye -> page se
                if len(members) == 1 and ENUMERATE_VARIANTS:
                    members = enumerate_variants_via_page(page, cat) or members
                for p in members:
                    rec = parse_product(p)
                    key = rec["PID"] or rec["slug"] or rec["Product Link"]
                    if key and key not in all_products:
                        all_products[key] = rec
                        new_count += 1

            print(f"  page {pg}: {len(page_products)} products ({new_count} new), total {len(all_products)}")
            if new_count == 0:
                break

        browser.close()
    return list(all_products.values())

def _extract_product_list(data):
    """Feed JSON me products ka array dhoondo (key naam change ho sakte hain)."""
    if isinstance(data, dict):
        for k in ("products", "catalogs", "data", "results", "items", "feed"):
            v = data.get(k)
            if isinstance(v, list) and v and isinstance(v[0], dict):
                return v
            if isinstance(v, dict):
                got = _extract_product_list(v)
                if got:
                    return got
    if isinstance(data, list) and data and isinstance(data[0], dict):
        return data
    return []

# ----------------------------------------------------------------------------
# Excel update: aaj ka selling-price column add + delta compute
# ----------------------------------------------------------------------------
def update_excel(records, handle, label):
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    OUT_DIR.mkdir(parents=True, exist_ok=True)
    path = OUT_DIR / f"price_{handle}.xlsx"
    sell_col_name = f"Sell {TODAY}"

    if path.exists():
        wb = openpyxl.load_workbook(path)
        ws = wb.active
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Prices"
        for i, h in enumerate(STATIC_COLS, start=1):
            ws.cell(row=1, column=i, value=h)

    # current headers
    headers = [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)]
    headers = [h for h in headers if h is not None]

    # dated sell columns abhi tak jo hain
    date_cols = [h for h in headers if str(h).startswith("Sell ")]

    # agar aaj ka column nahi hai to add karo (delta columns se pehle)
    # pehle purane delta columns hata do (end me dubara banayenge)
    for dc in ["Δ (last-prev)", "Δ%"]:
        if dc in headers:
            idx = headers.index(dc) + 1
            ws.delete_cols(idx, 1)
            headers = [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)]
            headers = [h for h in headers if h is not None]

    if sell_col_name not in headers:
        col = len(headers) + 1
        ws.cell(row=1, column=col, value=sell_col_name)
        headers.append(sell_col_name)

    col_idx = {h: i + 1 for i, h in enumerate(headers)}

    # PID -> row map (existing)
    pid_col = col_idx["PID"]
    row_of = {}
    for r in range(2, ws.max_row + 1):
        v = ws.cell(row=r, column=pid_col).value
        if v not in (None, ""):
            row_of[str(v)] = r

    # records likho
    for rec in records:
        pid = str(rec.get("PID"))
        if pid in row_of:
            r = row_of[pid]
        else:
            r = ws.max_row + 1 if ws.max_row >= 2 or ws.cell(row=2, column=1).value else 2
            # safe next empty row
            r = ws.max_row + 1
            row_of[pid] = r
        # static/latest fields refresh
        for key in STATIC_COLS:
            if key in col_idx:
                ws.cell(row=r, column=col_idx[key], value=rec.get(key))
        # aaj ka selling price
        ws.cell(row=r, column=col_idx[sell_col_name], value=rec.get("selling"))

    # delta columns (last 2 dated) add karo
    date_cols = [h for h in [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)]
                 if h and str(h).startswith("Sell ")]
    if len(date_cols) >= 2:
        from openpyxl.utils import get_column_letter as gcl
        last = date_cols[-1]; prev = date_cols[-2]
        hmap = {ws.cell(row=1, column=c).value: c for c in range(1, ws.max_column + 1)}
        lc = gcl(hmap[last]); pc = gcl(hmap[prev])
        dcol = ws.max_column + 1
        ws.cell(row=1, column=dcol, value="Δ (last-prev)")
        ws.cell(row=1, column=dcol + 1, value="Δ%")
        for r in range(2, ws.max_row + 1):
            if ws.cell(row=r, column=hmap[last]).value is None and ws.cell(row=r, column=pc_idx(hmap, prev)).value is None:
                continue
            ws.cell(row=r, column=dcol, value=f"={lc}{r}-{pc}{r}")
            ws.cell(row=r, column=dcol + 1,
                    value=f"=IFERROR(({lc}{r}-{pc}{r})/{pc}{r},\"\")")
            ws.cell(row=r, column=dcol + 1).number_format = "0.0%"

    # styling
    bold = Font(name="Arial", bold=True, color="FFFFFF")
    fill = PatternFill("solid", fgColor="4472C4")
    for c in range(1, ws.max_column + 1):
        cell = ws.cell(row=1, column=c)
        cell.font = bold
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.freeze_panes = "B2"
    for c in range(1, ws.max_column + 1):
        from openpyxl.utils import get_column_letter as gcl
        ws.column_dimensions[gcl(c)].width = 16
    # link column thoda chauda
    if "Product Link" in col_idx:
        from openpyxl.utils import get_column_letter as gcl
        ws.column_dimensions[gcl(col_idx["Product Link"])].width = 40
    if "Catalog Name" in col_idx:
        from openpyxl.utils import get_column_letter as gcl
        ws.column_dimensions[gcl(col_idx["Catalog Name"])].width = 30

    wb.save(path)
    print(f"  saved -> {path}  ({len(records)} SKUs, column '{sell_col_name}')")
    return path

def pc_idx(hmap, name):
    return hmap[name]

def write_appsscript_list(records, handle):
    """Discovered saare listings ka ready {sku,url} array -> Google Apps Script me paste karne ke liye."""
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    path = OUT_DIR / f"appsscript_products_{handle}.js"
    lines = ["// Ye poora PRODUCTS array Code.gs me replace kar do (auto-generated):", "var PRODUCTS = ["]
    for r in records:
        sku = (str(r.get("Catalog Name") or "")).replace('"', "'")
        link = r.get("Product Link") or ""
        lines.append('  { sku: "%s", url: "%s" },' % (sku, link))
    lines.append("];")
    path.write_text("\n".join(lines), encoding="utf-8")
    print(f"  wrote -> {path}  ({len(records)} listings)")

# ----------------------------------------------------------------------------
def main():
    print(f"Meesho Price Tracker  |  {TODAY}")
    for store in STORES:
        print(f"\n== {store['label']}  ({store['handle']}) ==")
        try:
            recs = scrape_store(store["handle"])
        except Exception as e:
            print(f"  ERROR scraping {store['handle']}: {e}")
            continue
        if not recs:
            print("  Koi product nahi mila (feed structure badal gaya ho sakta hai). "
                  "Debug: HEADLESS=False karke dekho.")
            continue
        update_excel(recs, store["handle"], store["label"])
        write_appsscript_list(recs, store["handle"])
    print("\nDone.")

if __name__ == "__main__":
    main()
