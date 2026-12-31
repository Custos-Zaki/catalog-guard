# CatalogGuard

Repair messy Shopify & WooCommerce supplier CSV/XLSX files and catch silent data wipes **before** you import them into a live store.

## Why It Exists
Based on verified 2025–2026 Shopify & WooCommerce merchant catalog issues:
- Semicolon (`;`) delimiters & legacy CP1252/Latin-1 encodings (`Café` turning into mojibake)
- Shifted or renamed supplier/Airtable columns wiping product descriptions on overwrite
- Missing required columns (`Handle`, `Variant Inventory Policy`, `ID`/`SKU`) causing cryptic errors or duplicate products
- Large multi-variant catalogs (10,000+ rows) hitting upload caps or splitting product variants across files

## What `catalog_guard.py` Does (Runs Locally — No Store Login Required)
1. **Auto-Repair:** Detects encoding (`utf-8-sig`, `utf-8`, `cp1252`, `latin-1`) and delimiter (`,`, `;`, `\t`, `|`), reads `.csv` or `.xlsx`, drops blank garbage rows/columns, and normalizes EU currency formats (`1.299,50 €` -> `1299.50`).
2. **Cross-Schema Mapping:** Maps renamed/shifted headers into canonical Shopify or WooCommerce templates while preserving custom columns.
3. **Backup Diff Guard:** Compares incoming rows against your untouched backup CSV to flag **silent wipes** (non-empty descriptions/titles/prices turned blank), **>50% price drops**, and **WooCommerce duplicate-product risk**.
4. **Variant-Aware Auto-Splitter:** Splits 12,000+ row catalogs into safe upload chunks without ever splitting a product `Handle`/`Parent` variant group across two files.

## Verified Stress Test Results
- `pytest -v test_catalog_guard.py`: **6/6 passed in 0.75s**
- 12,000 rows (3,000 products × 4 variants) split into 5 variant-safe chunks: **0.2354s** (`0` split handles)

## Quick Usage
```bash
python3 catalog_guard.py messy_supplier.csv --target shopify --backup shopify_backup.csv --max-rows 2500 --out-dir ./out
```

## Free Sample Rescue (Beta)
Want to test it on **1 anonymized / dummy CSV or XLSX** (no customer data, no store credentials)?  
Open a GitHub Issue in this repo with a synthetic sample or email **`YOUR_EMAIL_HERE`**.
