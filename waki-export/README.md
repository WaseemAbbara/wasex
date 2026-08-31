# WAKI GCC product export

Scraped from [wakigcc.com](https://wakigcc.com).

## Deliverables

| Path | Description |
|------|-------------|
| `WAKI_Products_Export.xlsx` | Catalog data: SKU, English/Arabic names, price |
| `WAKI-Products-Photos/` | **Photos: one subfolder per product (SKU)** |
| `WAKI_Products_Export.csv` | Same data as CSV |

## Photo folder layout

```
WAKI-Products-Photos/
  INDEX.csv
  README.txt
  WK-AB-50000246/
    01.jpg          ← primary
    02.jpg
    03.jpg
    product-info.txt
  CUP-SET-A-V1/
    01.jpg
    02.jpg
    …
```

Each product SKU is its own folder; all of that product’s pictures are inside it (numbered `01`, `02`, `03`, …).

## Coverage

- 153 product folders
- 470 photo files
