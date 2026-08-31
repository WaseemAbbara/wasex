#!/usr/bin/env python3
"""Rebuild data-only WAKI Excel (no embedded images). Photos live in product-images/."""
from __future__ import annotations

import json
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

OUT = Path(__file__).resolve().parent
XLSX = OUT / "WAKI_Products_Export.xlsx"

RED, RED_DARK, BLACK, CHARCOAL, GRAY = "D42F33", "A82226", "111111", "2B2B2B", "6B6B6B"
LIGHT_GRAY, ALT_ROW, WHITE, BORDER_C = "F5F5F5", "FAFAFA", "FFFFFF", "E5E5E5"
GREEN, GREEN_BG, RED_SOFT = "1B7F4E", "E8F6EF", "FDECEC"


def fill(c: str) -> PatternFill:
    return PatternFill("solid", fgColor=c)


def main() -> None:
    rows = json.loads((OUT / "products_merged.json").read_text(encoding="utf-8"))
    n_imgs = sum(
        1
        for p in (OUT / "product-images").iterdir()
        if p.suffix.lower() in {".jpg", ".jpeg", ".png", ".webp"}
    )
    thin = Border(
        left=Side(style="thin", color=BORDER_C),
        right=Side(style="thin", color=BORDER_C),
        top=Side(style="thin", color=BORDER_C),
        bottom=Side(style="thin", color=BORDER_C),
    )
    wb = Workbook()

    cover = wb.active
    cover.title = "Cover"
    cover.sheet_view.showGridLines = False
    for r in range(1, 10):
        for c in range(1, 8):
            cover.cell(r, c).fill = fill(BLACK)
    cover.merge_cells("B3:F3")
    cover["B3"] = "WAKI"
    cover["B3"].font = Font(name="Calibri", size=42, bold=True, color=WHITE)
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
        ("English", str(sum(1 for r in rows if r.get("name_en")))),
        ("Arabic", str(sum(1 for r in rows if r.get("name_ar")))),
        ("Image files", str(n_imgs)),
    ]
    cover.cell(12, 2, "CATALOG SNAPSHOT").font = Font(name="Calibri", size=11, bold=True, color=GRAY)
    for i, (lab, val) in enumerate(stats):
        col = 2 + i
        for rr in (13, 14, 15):
            cover.cell(rr, col).fill = fill(LIGHT_GRAY)
            cover.cell(rr, col).border = thin
        cover.cell(13, col, val).font = Font(name="Calibri", size=28, bold=True, color=BLACK)
        cover.cell(13, col).alignment = Alignment(horizontal="center", vertical="center")
        cover.cell(14, col, lab).font = Font(name="Calibri", size=10, color=GRAY)
        cover.cell(14, col).alignment = Alignment(horizontal="center", vertical="center")
    cover.cell(18, 2, "HOW TO USE").font = Font(name="Calibri", size=11, bold=True, color=GRAY)
    for i, n in enumerate(
        [
            "Open «Products» for SKU, names, and prices (no images inside Excel).",
            "All product photos are in the product-images/ folder, named by SKU.",
            "Primary photo: SKU.jpg — extras: SKU_2.jpg, SKU_3.jpg, …",
            "Use filters on the Products sheet to search by SKU or category.",
        ]
    ):
        cover.cell(19 + i, 2, f"  {i+1}.  {n}").font = Font(name="Calibri", size=11, color=CHARCOAL)
    for c, w in enumerate([3, 18, 14, 14, 14, 14, 14], 1):
        cover.column_dimensions[get_column_letter(c)].width = w
    cover.row_dimensions[3].height = 52
    cover.row_dimensions[13].height = 40

    ws = wb.create_sheet("Products", 1)
    ws.sheet_view.showGridLines = False
    ws.merge_cells("A1:H1")
    ws["A1"] = "  WAKI  ·  Product Catalog"
    ws["A1"].font = Font(name="Calibri", size=16, bold=True, color=WHITE)
    ws["A1"].fill = fill(BLACK)
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 36
    ws.merge_cells("A2:H2")
    ws["A2"] = f"  {len(rows)} items  ·  Prices in QAR  ·  Photos are in product-images/ (named by SKU)"
    ws["A2"].font = Font(name="Calibri", size=10, color="CCCCCC")
    ws["A2"].fill = fill(CHARCOAL)
    ws.row_dimensions[2].height = 20
    for c in range(1, 9):
        ws.cell(3, c).fill = fill(RED)
    ws.row_dimensions[3].height = 4

    headers = ["#", "SKU", "English Name", "Arabic Name", "Price (QAR)", "Category", "Stock", "Product Link"]
    hf = Font(name="Calibri", size=11, bold=True, color=WHITE)
    hb = Border(
        left=Side(style="thin", color=RED_DARK),
        right=Side(style="thin", color=RED_DARK),
        top=Side(style="thin", color=RED_DARK),
        bottom=Side(style="medium", color=RED_DARK),
    )
    for col, h in enumerate(headers, 1):
        cell = ws.cell(4, col, h)
        cell.fill = fill(RED)
        cell.font = hf
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = hb
    ws.row_dimensions[4].height = 28

    font_body = Font(name="Calibri", size=10, color=BLACK)
    font_sku = Font(name="Consolas", size=9, bold=True, color=CHARCOAL)
    font_link = Font(name="Calibri", size=9, color="0563C1", underline="single")
    font_muted = Font(name="Calibri", size=8, color=GRAY)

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
            row.get("categories") or "—",
            "In Stock" if row.get("in_stock") else "Out of Stock",
            link,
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
        pc = ws.cell(r, 5)
        if row.get("price_value") is not None:
            pc.number_format = "#,##0.00"
            pc.font = Font(name="Calibri", size=11, bold=True, color=BLACK)
        pc.alignment = Alignment(horizontal="center", vertical="center")
        sc = ws.cell(r, 7)
        sc.alignment = Alignment(horizontal="center", vertical="center")
        if row.get("in_stock"):
            sc.fill = fill(GREEN_BG)
            sc.font = Font(name="Calibri", size=10, bold=True, color=GREEN)
        else:
            sc.fill = fill(RED_SOFT)
            sc.font = Font(name="Calibri", size=10, bold=True, color=RED)
        lc = ws.cell(r, 8)
        if link:
            lc.hyperlink = link
            lc.value = "Open product →"
            lc.font = font_link
            lc.alignment = Alignment(horizontal="center", vertical="center")
        else:
            lc.value = "—"
            lc.font = font_muted
        ws.row_dimensions[r].height = 22

    for col, w in {"A": 5, "B": 18, "C": 48, "D": 48, "E": 12, "F": 28, "G": 13, "H": 16}.items():
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A5"
    ws.auto_filter.ref = f"A4:H{4 + len(rows)}"

    ws3 = wb.create_sheet("Arabic-only")
    ws3.sheet_view.showGridLines = False
    ws3.merge_cells("A1:E1")
    ws3["A1"] = "  Arabic-only products  ·  No English SKU match"
    ws3["A1"].font = Font(name="Calibri", size=14, bold=True, color=WHITE)
    ws3["A1"].fill = fill(BLACK)
    ws3.row_dimensions[1].height = 32
    for c in range(1, 6):
        ws3.cell(2, c).fill = fill(RED)
    ws3.row_dimensions[2].height = 4
    for col, h in enumerate(["SKU", "Arabic Name", "Price (QAR)", "Product Link", "Note"], 1):
        cell = ws3.cell(3, col, h)
        cell.fill = fill(RED)
        cell.font = hf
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
                "Arabic storefront only",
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
        ws3.row_dimensions[r].height = 28
    for col, w in zip("ABCDE", [18, 55, 12, 12, 40]):
        ws3.column_dimensions[col].width = w
    ws3.freeze_panes = "A4"
    ws3.auto_filter.ref = f"A3:E{3 + max(len(ar_only), 1)}"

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
            ("Products in Excel", len(rows)),
            ("Image folder", "product-images/"),
            ("Image files (named by SKU)", n_imgs),
            ("Naming", "SKU.jpg, SKU_2.jpg, SKU_3.jpg, …"),
            ("Arabic-only SKUs", len(ar_only)),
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
    ws2.column_dimensions["B"].width = 45

    wb.save(XLSX)
    print(f"Wrote {XLSX} ({XLSX.stat().st_size:,} bytes) — no embedded images; {n_imgs} files in product-images/")


if __name__ == "__main__":
    main()
