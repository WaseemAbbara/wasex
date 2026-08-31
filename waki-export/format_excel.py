#!/usr/bin/env python3
"""Format WAKI_Products_Export.xlsx with polished WAKI brand design.

Reads products_merged.json + thumbs/images and writes the workbook.
"""
from __future__ import annotations

import json
from pathlib import Path

from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from PIL import Image as PILImage

OUT = Path(__file__).resolve().parent
THUMBS = OUT / "thumbs"
XLSX = OUT / "WAKI_Products_Export.xlsx"

RED = "D42F33"
RED_DARK = "A82226"
BLACK = "111111"
CHARCOAL = "2B2B2B"
GRAY = "6B6B6B"
LIGHT_GRAY = "F5F5F5"
ALT_ROW = "FAFAFA"
WHITE = "FFFFFF"
BORDER_C = "E5E5E5"
GREEN = "1B7F4E"
GREEN_BG = "E8F6EF"
RED_SOFT = "FDECEC"


def fill(hex_color: str) -> PatternFill:
    return PatternFill("solid", fgColor=hex_color)


def main() -> None:
    THUMBS.mkdir(exist_ok=True)
    rows = json.loads((OUT / "products_merged.json").read_text(encoding="utf-8"))
    thin = Border(
        left=Side(style="thin", color=BORDER_C),
        right=Side(style="thin", color=BORDER_C),
        top=Side(style="thin", color=BORDER_C),
        bottom=Side(style="thin", color=BORDER_C),
    )

    wb = Workbook()

    # Cover
    cover = wb.active
    cover.title = "Cover"
    cover.sheet_view.showGridLines = False
    for r in range(1, 10):
        for c in range(1, 8):
            cover.cell(r, c).fill = fill(BLACK)
    cover.merge_cells("B3:F3")
    cover["B3"] = "WAKI"
    cover["B3"].font = Font(name="Calibri", size=42, bold=True, color=WHITE)
    cover["B3"].alignment = Alignment(horizontal="left", vertical="center")
    cover.merge_cells("B4:F4")
    cover["B4"] = "GCC Product Catalog Export"
    cover["B4"].font = Font(name="Calibri", size=18, color=RED)
    cover.merge_cells("B5:F5")
    cover["B5"] = "Drive Safe, Drive WAKI  ·  Sourced from wakigcc.com"
    cover["B5"].font = Font(name="Calibri", size=11, color="AAAAAA")
    for c in range(1, 8):
        cover.cell(10, c).fill = fill(RED)

    stats = [
        ("Products", str(len(rows))),
        ("With SKU", str(sum(1 for r in rows if r.get("sku")))),
        ("English names", str(sum(1 for r in rows if r.get("name_en")))),
        ("Arabic names", str(sum(1 for r in rows if r.get("name_ar")))),
        ("With photos", str(sum(1 for r in rows if r.get("primary_image")))),
    ]
    cover.cell(12, 2, "CATALOG SNAPSHOT").font = Font(name="Calibri", size=11, bold=True, color=GRAY)
    for i, (label, value) in enumerate(stats):
        col = 2 + i
        for rr in (13, 14, 15):
            cover.cell(rr, col).fill = fill(LIGHT_GRAY)
            cover.cell(rr, col).border = thin
        cover.cell(13, col, value).font = Font(name="Calibri", size=28, bold=True, color=BLACK)
        cover.cell(13, col).alignment = Alignment(horizontal="center", vertical="center")
        cover.cell(14, col, label).font = Font(name="Calibri", size=10, color=GRAY)
        cover.cell(14, col).alignment = Alignment(horizontal="center", vertical="center")

    cover.cell(18, 2, "HOW TO USE").font = Font(name="Calibri", size=11, bold=True, color=GRAY)
    for i, note in enumerate(
        [
            "Open the «Products» sheet for the full catalog with photos.",
            "Use filters in the header row to search by SKU, category, or stock.",
            "Arabic-only items (no English SKU match) are listed on «Arabic-only».",
            "«All Image URLs» holds full-resolution photo links from the live site.",
        ]
    ):
        cover.cell(19 + i, 2, f"  {i+1}.  {note}").font = Font(name="Calibri", size=11, color=CHARCOAL)

    for c, w in enumerate([3, 18, 16, 16, 16, 16, 14], 1):
        cover.column_dimensions[get_column_letter(c)].width = w
    cover.row_dimensions[3].height = 52
    cover.row_dimensions[13].height = 40

    # Products
    ws = wb.create_sheet("Products", 1)
    ws.sheet_view.showGridLines = False
    ws.merge_cells("A1:J1")
    ws["A1"] = "  WAKI  ·  Product Catalog"
    ws["A1"].font = Font(name="Calibri", size=16, bold=True, color=WHITE)
    ws["A1"].fill = fill(BLACK)
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 36
    ws.merge_cells("A2:J2")
    ws["A2"] = f"  {len(rows)} items  ·  Prices in QAR  ·  Photos embedded  ·  Use column filters to search"
    ws["A2"].font = Font(name="Calibri", size=10, color="CCCCCC")
    ws["A2"].fill = fill(CHARCOAL)
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[2].height = 20
    for c in range(1, 11):
        ws.cell(3, c).fill = fill(RED)
    ws.row_dimensions[3].height = 4

    headers = [
        "#", "SKU", "English Name", "Arabic Name", "Price (QAR)",
        "Picture", "Category", "Stock", "Product Link", "All Image URLs",
    ]
    header_font = Font(name="Calibri", size=11, bold=True, color=WHITE)
    header_border = Border(
        left=Side(style="thin", color=RED_DARK),
        right=Side(style="thin", color=RED_DARK),
        top=Side(style="thin", color=RED_DARK),
        bottom=Side(style="medium", color=RED_DARK),
    )
    for col, h in enumerate(headers, 1):
        cell = ws.cell(4, col, h)
        cell.fill = fill(RED)
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = header_border
    ws.row_dimensions[4].height = 28

    font_body = Font(name="Calibri", size=10, color=BLACK)
    font_sku = Font(name="Consolas", size=9, bold=True, color=CHARCOAL)
    font_link = Font(name="Calibri", size=9, color="0563C1", underline="single")
    font_muted = Font(name="Calibri", size=8, color=GRAY)
    stock_yes_font = Font(name="Calibri", size=10, bold=True, color=GREEN)
    stock_no_font = Font(name="Calibri", size=10, bold=True, color=RED)

    embedded = 0
    for i, row in enumerate(rows):
        r = i + 5
        bg = fill(ALT_ROW if i % 2 else WHITE)
        link = row.get("url_en") or row.get("url_ar") or ""
        vals = [
            i + 1,
            row.get("sku") or "—",
            row.get("name_en") or "—",
            row.get("name_ar") or "—",
            row.get("price_value"),
            None,
            row.get("categories") or "—",
            "In Stock" if row.get("in_stock") else "Out of Stock",
            link,
            row.get("image_urls") or "",
        ]
        for col, val in enumerate(vals, 1):
            cell = ws.cell(r, col, val)
            cell.fill = bg
            cell.border = thin
            cell.font = font_body
            cell.alignment = Alignment(vertical="center", wrap_text=True)

        ws.cell(r, 1).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(r, 1).font = Font(name="Calibri", size=9, color=GRAY)
        ws.cell(r, 2).font = font_sku
        ws.cell(r, 3).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
        ws.cell(r, 4).alignment = Alignment(
            horizontal="right", vertical="center", wrap_text=True, readingOrder=2, indent=1
        )
        price_cell = ws.cell(r, 5)
        if row.get("price_value") is not None:
            price_cell.number_format = "#,##0.00"
            price_cell.font = Font(name="Calibri", size=11, bold=True, color=BLACK)
        price_cell.alignment = Alignment(horizontal="center", vertical="center")

        primary = row.get("primary_image") or ""
        if primary:
            src = OUT / primary
            if src.exists():
                thumb = THUMBS / f"{src.stem}_thumb.jpg"
                try:
                    if not thumb.exists() or thumb.stat().st_size == 0:
                        with PILImage.open(src) as im:
                            im = im.convert("RGB")
                            im.thumbnail((110, 110))
                            im.save(thumb, "JPEG", quality=88)
                    xl = XLImage(str(thumb))
                    xl.anchor = f"F{r}"
                    ws.add_image(xl)
                    embedded += 1
                except Exception:
                    ws.cell(r, 6, "—")
                    ws.cell(r, 6).font = font_muted

        ws.row_dimensions[r].height = 88
        ws.cell(r, 7).font = Font(name="Calibri", size=9, color=CHARCOAL)
        stock_cell = ws.cell(r, 8)
        stock_cell.alignment = Alignment(horizontal="center", vertical="center")
        if row.get("in_stock"):
            stock_cell.fill = fill(GREEN_BG)
            stock_cell.font = stock_yes_font
        else:
            stock_cell.fill = fill(RED_SOFT)
            stock_cell.font = stock_no_font
        link_cell = ws.cell(r, 9)
        if link:
            link_cell.hyperlink = link
            link_cell.value = "Open product →"
            link_cell.font = font_link
            link_cell.alignment = Alignment(horizontal="center", vertical="center")
        else:
            link_cell.value = "—"
            link_cell.font = font_muted
        ws.cell(r, 10).font = font_muted

    for col, w in {
        "A": 5, "B": 18, "C": 42, "D": 42, "E": 12,
        "F": 14, "G": 26, "H": 13, "I": 16, "J": 36,
    }.items():
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A5"
    ws.auto_filter.ref = f"A4:J{4 + len(rows)}"
    ws.page_setup.orientation = "landscape"

    # Arabic-only
    ws3 = wb.create_sheet("Arabic-only")
    ws3.sheet_view.showGridLines = False
    ws3.merge_cells("A1:E1")
    ws3["A1"] = "  Arabic-only products  ·  No English SKU match on live site"
    ws3["A1"].font = Font(name="Calibri", size=14, bold=True, color=WHITE)
    ws3["A1"].fill = fill(BLACK)
    ws3.row_dimensions[1].height = 32
    for c in range(1, 6):
        ws3.cell(2, c).fill = fill(RED)
    ws3.row_dimensions[2].height = 4
    for col, h in enumerate(["SKU", "Arabic Name", "Price (QAR)", "Product Link", "Note"], 1):
        cell = ws3.cell(3, col, h)
        cell.fill = fill(RED)
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin

    ar_only = [r for r in rows if not r.get("name_en")]
    for i, row in enumerate(ar_only):
        r = i + 4
        bg = fill(ALT_ROW if i % 2 else WHITE)
        link = row.get("url_ar") or ""
        for col, val in enumerate(
            [
                row.get("sku") or "—",
                row.get("name_ar") or "—",
                row.get("price_value"),
                link,
                "Arabic storefront only — no English product with this SKU",
            ],
            1,
        ):
            cell = ws3.cell(r, col, val)
            cell.fill = bg
            cell.border = thin
            cell.font = font_body
            cell.alignment = Alignment(vertical="center", wrap_text=True)
        ws3.cell(r, 2).alignment = Alignment(
            horizontal="right", vertical="center", wrap_text=True, readingOrder=2
        )
        if row.get("price_value") is not None:
            ws3.cell(r, 3).number_format = "#,##0.00"
            ws3.cell(r, 3).font = Font(name="Calibri", size=11, bold=True, color=BLACK)
            ws3.cell(r, 3).alignment = Alignment(horizontal="center", vertical="center")
        if link:
            ws3.cell(r, 4).hyperlink = link
            ws3.cell(r, 4).value = "Open →"
            ws3.cell(r, 4).font = font_link
            ws3.cell(r, 4).alignment = Alignment(horizontal="center", vertical="center")
        ws3.cell(r, 5).font = font_muted
        ws3.row_dimensions[r].height = 36
    for col, w in zip("ABCDE", [18, 55, 12, 12, 50]):
        ws3.column_dimensions[col].width = w
    ws3.freeze_panes = "A4"
    ws3.auto_filter.ref = f"A3:E{3 + max(len(ar_only), 1)}"

    # Summary
    ws2 = wb.create_sheet("Summary")
    ws2.sheet_view.showGridLines = False
    ws2.merge_cells("A1:B1")
    ws2["A1"] = "  Export Summary"
    ws2["A1"].font = Font(name="Calibri", size=16, bold=True, color=WHITE)
    ws2["A1"].fill = fill(BLACK)
    ws2.row_dimensions[1].height = 32
    for c in range(1, 3):
        ws2.cell(2, c).fill = fill(RED)
    ws2.row_dimensions[2].height = 4
    for i, (lab, val) in enumerate(
        [
            ("Source website", "https://wakigcc.com"),
            ("English products (API)", 142),
            ("Arabic products (API)", 153),
            ("Rows in Products sheet", len(rows)),
            ("Unique SKUs", sum(1 for r in rows if r.get("sku"))),
            ("Rows with English name", sum(1 for r in rows if r.get("name_en"))),
            ("Rows with Arabic name", sum(1 for r in rows if r.get("name_ar"))),
            ("Arabic-only SKUs", len(ar_only)),
            ("Thumbnails embedded", embedded),
            ("Currency", "QAR"),
        ]
    ):
        r = i + 4
        bg = fill(ALT_ROW if i % 2 else WHITE)
        a, b = ws2.cell(r, 1, lab), ws2.cell(r, 2, val)
        a.font = Font(name="Calibri", size=11, color=GRAY)
        b.font = Font(name="Calibri", size=11, bold=True, color=BLACK)
        a.fill = b.fill = bg
        a.border = b.border = thin
        a.alignment = b.alignment = Alignment(vertical="center", indent=1)
        ws2.row_dimensions[r].height = 22
    ws2.column_dimensions["A"].width = 32
    ws2.column_dimensions["B"].width = 40

    wb.save(XLSX)
    print(f"Wrote {XLSX} ({XLSX.stat().st_size:,} bytes), embedded={embedded}")


if __name__ == "__main__":
    main()
