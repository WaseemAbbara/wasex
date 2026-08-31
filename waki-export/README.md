# WAKI GCC product export

Scraped from [wakigcc.com](https://wakigcc.com) (WooCommerce Store API).

## Deliverables

| File | Description |
|------|-------------|
| `WAKI_Products_Export.xlsx` | All products: SKU, English name, Arabic name, price, **embedded picture**, image URLs, links |
| `WAKI_Products_Export.csv` | Same data without embedded images |
| `products_merged.json` | Machine-readable merged rows |
| `scrape_waki_products.py` | Re-runnable scraper |

Full-resolution product images are also available as `WAKI_Product_Images.zip` in the agent artifacts folder (too large for git).

## Coverage

- **142** English catalog products
- **153** Arabic catalog products
- **153** Excel rows (SKU-matched union; Arabic-only SKUs kept as separate rows)
- Every row has at least one product image

Arabic-only rows (no English product with the same SKU) are listed on the **Arabic-only SKUs** sheet.
