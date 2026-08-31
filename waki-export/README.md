# WAKI GCC product export

Scraped from [wakigcc.com](https://wakigcc.com).

## Deliverables

| Path | Description |
|------|-------------|
| `WAKI_Products_Export.xlsx` | Catalog data: SKU, English/Arabic names, price (no images inside) |
| `WAKI_Products_Export.csv` | Same data as CSV |
| `product-images/` | **All product photos, named by SKU** |
| `product-images/INDEX.csv` | Maps each filename → SKU / names / source URL |

## Image naming (`product-images/`)

- Primary photo: `SKU.jpg` (or `.jpeg` / `.png`)
- Extra photos: `SKU_2.jpg`, `SKU_3.jpg`, …
- One item with no SKU on the site: `NO-SKU-10665.jpg`

Examples: `WK-AB-50000246.jpg`, `CUP-SET-A-V1_2.jpg`, `MARVO-CS20.jpg`

## Coverage

- 153 products in Excel
- 470 image files in `product-images/`
