#!/usr/bin/env python3
"""Scrape all WAKI GCC products (EN + AR) into Excel with images."""

from __future__ import annotations

import html
import json
import re
import time
import urllib.parse
import urllib.request
from pathlib import Path

from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Font, PatternFill
from PIL import Image as PILImage

BASE = "https://wakigcc.com"
STORE_API = f"{BASE}/wp-json/wc/store/v1/products"
OUT_DIR = Path(__file__).resolve().parent
IMG_DIR = OUT_DIR / "images"
XLSX_PATH = OUT_DIR / "WAKI_Products_Export.xlsx"
UA = "Mozilla/5.0 (compatible; WAKI-Product-Export/1.0)"


def fetch_json(url: str, retries: int = 4):
    last_err = None
    for attempt in range(retries):
        try:
            req = urllib.request.Request(url, headers={"User-Agent": UA})
            with urllib.request.urlopen(req, timeout=60) as resp:
                headers = {k.lower(): v for k, v in resp.headers.items()}
                data = json.load(resp)
                return data, headers
        except Exception as exc:  # noqa: BLE001
            last_err = exc
            time.sleep(2 ** attempt)
    raise RuntimeError(f"Failed to fetch {url}: {last_err}")


def fetch_all_products(lang: str | None = None) -> list[dict]:
    products: list[dict] = []
    page = 1
    while True:
        params = {"per_page": "100", "page": str(page)}
        if lang:
            params["lang"] = lang
        url = f"{STORE_API}?{urllib.parse.urlencode(params)}"
        data, headers = fetch_json(url)
        if not isinstance(data, list):
            raise RuntimeError(f"Unexpected response on page {page}: {data}")
        products.extend(data)
        total_pages = int(headers.get("x-wp-totalpages", "1") or 1)
        total = int(headers.get("x-wp-total", "0") or 0)
        print(f"  lang={lang or 'en'} page={page}/{total_pages} (+{len(data)}) total_so_far={len(products)} api_total={total}")
        if page >= total_pages or not data:
            break
        page += 1
        time.sleep(0.3)
    return products


def format_price(prices: dict | None) -> str:
    if not prices:
        return ""
    raw = prices.get("price") or prices.get("regular_price") or ""
    if raw in ("", None):
        return ""
    try:
        minor = int(prices.get("currency_minor_unit") or 2)
        value = int(raw) / (10**minor)
        currency = prices.get("currency_code") or "QAR"
        return f"{value:.2f} {currency}"
    except (TypeError, ValueError):
        return str(raw)


def price_number(prices: dict | None) -> float | None:
    if not prices:
        return None
    raw = prices.get("price") or prices.get("regular_price") or ""
    if raw in ("", None):
        return None
    try:
        minor = int(prices.get("currency_minor_unit") or 2)
        return int(raw) / (10**minor)
    except (TypeError, ValueError):
        return None


def unique_image_urls(product: dict) -> list[str]:
    seen = set()
    urls = []
    for img in product.get("images") or []:
        src = (img or {}).get("src") or ""
        if not src or src in seen:
            continue
        seen.add(src)
        urls.append(src)
    return urls


def safe_filename(sku: str, product_id: int, url: str, index: int) -> str:
    base = sku.strip() or f"id-{product_id}"
    base = re.sub(r"[^\w.\-]+", "_", base)
    path = urllib.parse.urlparse(url).path
    ext = Path(path).suffix.lower()
    if ext not in {".jpg", ".jpeg", ".png", ".webp", ".gif"}:
        ext = ".jpg"
    if index == 0:
        return f"{base}{ext}"
    return f"{base}_{index}{ext}"


def download_image(url: str, dest: Path, retries: int = 3) -> bool:
    if dest.exists() and dest.stat().st_size > 0:
        return True
    last_err = None
    for attempt in range(retries):
        try:
            req = urllib.request.Request(url, headers={"User-Agent": UA})
            with urllib.request.urlopen(req, timeout=60) as resp:
                data = resp.read()
            dest.write_bytes(data)
            return True
        except Exception as exc:  # noqa: BLE001
            last_err = exc
            time.sleep(1 + attempt)
    print(f"  WARN: failed image {url}: {last_err}")
    return False


def clean_name(name: str | None) -> str:
    if not name:
        return ""
    name = html.unescape(name)
    # Many AR titles end with " (Copy)" from translation workflow
    name = re.sub(r"\s*\(Copy\)\s*$", "", name).strip()
    return re.sub(r"\s+", " ", name)


def index_by_sku(products: list[dict]) -> dict[str, dict]:
    by_sku: dict[str, dict] = {}
    for p in products:
        sku = (p.get("sku") or "").strip()
        if not sku:
            continue
        # Prefer first occurrence; later duplicates keep first
        by_sku.setdefault(sku, p)
    return by_sku


def index_by_id(products: list[dict]) -> dict[int, dict]:
    return {int(p["id"]): p for p in products if p.get("id") is not None}


def main() -> None:
    IMG_DIR.mkdir(parents=True, exist_ok=True)

    print("Fetching English products...")
    en_products = fetch_all_products(lang=None)
    print("Fetching Arabic products...")
    ar_products = fetch_all_products(lang="ar")

    en_by_sku = index_by_sku(en_products)
    ar_by_sku = index_by_sku(ar_products)

    # Union of all SKUs + products missing SKU (keyed by id)
    all_skus = sorted(set(en_by_sku) | set(ar_by_sku))
    en_no_sku = [p for p in en_products if not (p.get("sku") or "").strip()]
    ar_no_sku = [p for p in ar_products if not (p.get("sku") or "").strip()]

    rows: list[dict] = []

    for sku in all_skus:
        en = en_by_sku.get(sku)
        ar = ar_by_sku.get(sku)
        primary = en or ar
        assert primary is not None
        urls = unique_image_urls(en or {}) or unique_image_urls(ar or {})
        local_paths: list[str] = []
        for i, url in enumerate(urls):
            fname = safe_filename(sku, int(primary["id"]), url, i)
            dest = IMG_DIR / fname
            if download_image(url, dest):
                local_paths.append(str(dest.relative_to(OUT_DIR)))
            time.sleep(0.05)

        rows.append(
            {
                "sku": sku,
                "name_en": clean_name((en or {}).get("name")),
                "name_ar": clean_name((ar or {}).get("name")),
                "price": format_price((en or ar).get("prices")),
                "price_value": price_number((en or ar).get("prices")),
                "currency": ((en or ar).get("prices") or {}).get("currency_code") or "QAR",
                "product_id_en": (en or {}).get("id", ""),
                "product_id_ar": (ar or {}).get("id", ""),
                "url_en": (en or {}).get("permalink", ""),
                "url_ar": (ar or {}).get("permalink", ""),
                "image_urls": " | ".join(urls),
                "image_files": " | ".join(local_paths),
                "primary_image": local_paths[0] if local_paths else "",
                "categories": ", ".join(
                    c.get("name", "") for c in ((en or ar).get("categories") or []) if c.get("name")
                ),
                "in_stock": (en or ar).get("is_in_stock"),
            }
        )

    # Products without SKU — list separately so nothing is dropped
    for p in en_no_sku:
        urls = unique_image_urls(p)
        local_paths = []
        pid = int(p["id"])
        for i, url in enumerate(urls):
            fname = safe_filename("", pid, url, i)
            dest = IMG_DIR / fname
            if download_image(url, dest):
                local_paths.append(str(dest.relative_to(OUT_DIR)))
        rows.append(
            {
                "sku": "",
                "name_en": clean_name(p.get("name")),
                "name_ar": "",
                "price": format_price(p.get("prices")),
                "price_value": price_number(p.get("prices")),
                "currency": (p.get("prices") or {}).get("currency_code") or "QAR",
                "product_id_en": pid,
                "product_id_ar": "",
                "url_en": p.get("permalink", ""),
                "url_ar": "",
                "image_urls": " | ".join(urls),
                "image_files": " | ".join(local_paths),
                "primary_image": local_paths[0] if local_paths else "",
                "categories": ", ".join(c.get("name", "") for c in (p.get("categories") or []) if c.get("name")),
                "in_stock": p.get("is_in_stock"),
            }
        )

    # Arabic-only without SKU (or SKU not matched — already in all_skus if they have SKU)
    matched_ar_ids = {int(ar_by_sku[s]["id"]) for s in all_skus if s in ar_by_sku}
    for p in ar_products:
        pid = int(p["id"])
        sku = (p.get("sku") or "").strip()
        if sku:
            continue  # already handled via SKU union
        if pid in matched_ar_ids:
            continue
        urls = unique_image_urls(p)
        local_paths = []
        for i, url in enumerate(urls):
            fname = safe_filename("", pid, url, i)
            dest = IMG_DIR / fname
            if download_image(url, dest):
                local_paths.append(str(dest.relative_to(OUT_DIR)))
        rows.append(
            {
                "sku": "",
                "name_en": "",
                "name_ar": clean_name(p.get("name")),
                "price": format_price(p.get("prices")),
                "price_value": price_number(p.get("prices")),
                "currency": (p.get("prices") or {}).get("currency_code") or "QAR",
                "product_id_en": "",
                "product_id_ar": pid,
                "url_en": "",
                "url_ar": p.get("permalink", ""),
                "image_urls": " | ".join(urls),
                "image_files": " | ".join(local_paths),
                "primary_image": local_paths[0] if local_paths else "",
                "categories": ", ".join(c.get("name", "") for c in (p.get("categories") or []) if c.get("name")),
                "in_stock": p.get("is_in_stock"),
            }
        )

    # Sort: SKU rows first alphabetically, then blank SKU
    rows.sort(key=lambda r: (r["sku"] == "", r["sku"], r["name_en"] or r["name_ar"]))

    # Save raw JSON for traceability
    (OUT_DIR / "products_en.json").write_text(json.dumps(en_products, ensure_ascii=False, indent=2), encoding="utf-8")
    (OUT_DIR / "products_ar.json").write_text(json.dumps(ar_products, ensure_ascii=False, indent=2), encoding="utf-8")
    (OUT_DIR / "products_merged.json").write_text(json.dumps(rows, ensure_ascii=False, indent=2), encoding="utf-8")

    # Excel
    thumbs_dir = OUT_DIR / "thumbs"
    thumbs_dir.mkdir(exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "Products"

    headers = [
        "SKU",
        "English Name",
        "Arabic Name",
        "Price (QAR)",
        "Picture",
        "Image File",
        "All Image URLs",
        "Categories",
        "In Stock",
        "Product URL (EN)",
        "Product URL (AR)",
        "Product ID (EN)",
        "Product ID (AR)",
    ]
    header_fill = PatternFill("solid", fgColor="1F4E79")
    header_font = Font(color="FFFFFF", bold=True)
    for col, h in enumerate(headers, 1):
        cell = ws.cell(1, col, h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws.row_dimensions[1].height = 24
    ws.freeze_panes = "A2"

    for r_idx, row in enumerate(rows, 2):
        ws.cell(r_idx, 1, row["sku"])
        ws.cell(r_idx, 2, row["name_en"])
        ws.cell(r_idx, 3, row["name_ar"])
        price_cell = ws.cell(r_idx, 4, row["price_value"] if row["price_value"] is not None else row["price"])
        if row["price_value"] is not None:
            price_cell.number_format = "#,##0.00"
        # Picture column — embed primary image thumbnail
        img_rel = row["primary_image"]
        if img_rel:
            img_path = OUT_DIR / img_rel
            if img_path.exists():
                try:
                    thumb_path = thumbs_dir / f"{img_path.stem}_thumb.jpg"
                    with PILImage.open(img_path) as im:
                        im = im.convert("RGB")
                        im.thumbnail((120, 120))
                        im.save(thumb_path, "JPEG", quality=85)
                    xl_img = XLImage(str(thumb_path))
                    xl_img.anchor = f"E{r_idx}"
                    ws.add_image(xl_img)
                    ws.row_dimensions[r_idx].height = 92
                except Exception as exc:  # noqa: BLE001
                    ws.cell(r_idx, 5, f"(embed failed: {exc})")
        ws.cell(r_idx, 6, row["image_files"])
        ws.cell(r_idx, 7, row["image_urls"])
        ws.cell(r_idx, 8, row["categories"])
        ws.cell(r_idx, 9, "Yes" if row["in_stock"] else "No")
        c_en = ws.cell(r_idx, 10, row["url_en"])
        if row["url_en"]:
            c_en.hyperlink = row["url_en"]
            c_en.style = "Hyperlink"
        c_ar = ws.cell(r_idx, 11, row["url_ar"])
        if row["url_ar"]:
            c_ar.hyperlink = row["url_ar"]
            c_ar.style = "Hyperlink"
        ws.cell(r_idx, 12, row["product_id_en"])
        ws.cell(r_idx, 13, row["product_id_ar"])

        for col in range(1, 14):
            ws.cell(r_idx, col).alignment = Alignment(vertical="center", wrap_text=True)

    widths = {
        "A": 16,
        "B": 55,
        "C": 55,
        "D": 12,
        "E": 14,
        "F": 28,
        "G": 40,
        "H": 28,
        "I": 10,
        "J": 40,
        "K": 40,
        "L": 14,
        "M": 14,
    }
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

    # Summary sheet
    ws2 = wb.create_sheet("Summary")
    ws2["A1"] = "WAKI GCC Product Export"
    ws2["A1"].font = Font(bold=True, size=14)
    ws2["A3"] = "English products fetched"
    ws2["B3"] = len(en_products)
    ws2["A4"] = "Arabic products fetched"
    ws2["B4"] = len(ar_products)
    ws2["A5"] = "Rows in export (SKU-matched + orphans)"
    ws2["B5"] = len(rows)
    ws2["A6"] = "Unique SKUs"
    ws2["B6"] = len(all_skus)
    ws2["A7"] = "EN products without SKU"
    ws2["B7"] = len(en_no_sku)
    ws2["A8"] = "AR products without SKU"
    ws2["B8"] = len(ar_no_sku)
    ws2["A9"] = "Source"
    ws2["B9"] = BASE
    ws2["A10"] = "Images folder"
    ws2["B10"] = str(IMG_DIR)
    ws2.column_dimensions["A"].width = 40
    ws2.column_dimensions["B"].width = 60

    ws3 = wb.create_sheet("Arabic-only SKUs")
    ws3.append(["SKU", "Arabic Name", "Price", "AR URL", "Notes"])
    for row in rows:
        if not row.get("name_en"):
            ws3.append(
                [
                    row.get("sku"),
                    row.get("name_ar"),
                    row.get("price_value"),
                    row.get("url_ar"),
                    "Present on Arabic storefront; no English product with same SKU",
                ]
            )

    wb.save(XLSX_PATH)
    print(f"\nWrote {XLSX_PATH}")
    print(f"EN={len(en_products)} AR={len(ar_products)} export_rows={len(rows)} images={len(list(IMG_DIR.glob('*')))}")


if __name__ == "__main__":
    main()
