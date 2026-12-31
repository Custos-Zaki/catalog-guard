#!/usr/bin/env python3
"""CatalogGuard Core Engine — Cross-Platform CSV/XLSX Repair, Diff Guard & Auto-Splitter.

Addresses verified 2025-2026 merchant pain points (Shopify & WooCommerce):
  1. Auto-detects encoding (UTF-8-SIG, UTF-8, CP1252, Latin-1) & delimiters (',', ';', '\\t', '|')
  2. Accepts CSV or Excel (.xlsx) input, strips blank garbage rows/columns & invisible BOMs
  3. Maps shifted/renamed supplier/Airtable headers to canonical Shopify or WooCommerce schemas
  4. Validates required columns, duplicate SKUs/IDs, invalid prices, and inventory policy values
  5. Backup Diff Guard: compares incoming file against baseline CSV to catch silent wipes
     (e.g., blanked descriptions/categories), >50% price drops, and accidental duplicate creation
  6. Variant-Aware Auto-Splitter: splits large catalogs into safe chunks without ever splitting
     a product's Handle / parent-variant group across files (preventing 15MB/freeze failures)
"""

from __future__ import annotations

import argparse
import csv
import io
import json
import re
import sys
import time
from collections import Counter, defaultdict
from dataclasses import dataclass, field, asdict
from pathlib import Path
from typing import Any

# Canonical header schemas & fuzzy aliases (Shopify / WooCommerce / Supplier / Airtable)
SHOPIFY_CANONICAL = [
    "Handle",
    "Title",
    "Body (HTML)",
    "Vendor",
    "Type",
    "Tags",
    "Published",
    "Option1 Name",
    "Option1 Value",
    "Variant SKU",
    "Variant Grams",
    "Variant Inventory Tracker",
    "Variant Inventory Qty",
    "Variant Inventory Policy",
    "Variant Fulfillment Service",
    "Variant Price",
    "Variant Compare At Price",
    "Image Src",
    "Variant Image",
    "Status",
]

SHOPIFY_ALIASES: dict[str, list[str]] = {
    "Handle": ["handle", "slug", "url handle", "product handle", "product_handle", "id_handle"],
    "Title": ["title", "product title", "product_name", "product name", "name", "item name", "item_name"],
    "Body (HTML)": ["body (html)", "body html", "body", "description", "product description", "desc", "html description"],
    "Vendor": ["vendor", "brand", "supplier", "manufacturer", "maker"],
    "Type": ["type", "product type", "product_type", "category", "product category"],
    "Tags": ["tags", "tag", "keywords", "labels"],
    "Published": ["published", "is_published", "live", "visible"],
    "Option1 Name": ["option1 name", "option 1 name", "opt1 name", "variant option"],
    "Option1 Value": ["option1 value", "option 1 value", "opt1 value", "size", "color", "variant"],
    "Variant SKU": ["variant sku", "sku", "product sku", "item sku", "part number", "mpn", "code"],
    "Variant Grams": ["variant grams", "grams", "weight (g)", "weight_grams"],
    "Variant Inventory Tracker": ["variant inventory tracker", "inventory tracker"],
    "Variant Inventory Qty": ["variant inventory qty", "qty", "quantity", "stock", "inventory", "stock qty", "on hand"],
    "Variant Inventory Policy": ["variant inventory policy", "inventory policy", "oversell policy", "backorder policy"],
    "Variant Fulfillment Service": ["variant fulfillment service", "fulfillment service"],
    "Variant Price": ["variant price", "price", "retail price", "sale price", "unit price", "msrp", "regular price"],
    "Variant Compare At Price": ["variant compare at price", "compare at price", "compare_at_price", "original price"],
    "Image Src": ["image src", "image", "image url", "image_url", "photo", "main image"],
    "Variant Image": ["variant image", "variant image url", "variant_img"],
    "Status": ["status", "state", "product status"],
}

WOO_CANONICAL = [
    "ID",
    "Type",
    "SKU",
    "Name",
    "Published",
    "Short description",
    "Description",
    "Regular price",
    "Sale price",
    "Stock",
    "Categories",
    "Tags",
    "Images",
    "Parent",
]

WOO_ALIASES: dict[str, list[str]] = {
    "ID": ["id", "product id", "product_id", "post_id"],
    "Type": ["type", "product type", "product_type"],
    "SKU": ["sku", "variant sku", "product sku", "item sku", "code"],
    "Name": ["name", "title", "product name", "product_name", "item name"],
    "Published": ["published", "visible", "status"],
    "Short description": ["short description", "short_desc", "excerpt", "summary"],
    "Description": ["description", "body (html)", "body", "long description", "desc"],
    "Regular price": ["regular price", "regular_price", "price", "variant price", "retail price", "unit price"],
    "Sale price": ["sale price", "sale_price", "discount price"],
    "Stock": ["stock", "stock qty", "qty", "quantity", "inventory", "variant inventory qty"],
    "Categories": ["categories", "category", "product category", "type"],
    "Tags": ["tags", "tag", "keywords"],
    "Images": ["images", "image", "image src", "image url", "image_url"],
    "Parent": ["parent", "parent sku", "parent_sku", "handle"],
}

VALID_INVENTORY_POLICIES = {"deny", "continue"}
VALID_SHOPIFY_STATUS = {"active", "draft", "archived"}

CRITICAL_DIFF_FIELDS = {
    "shopify": ["Title", "Body (HTML)", "Vendor", "Type", "Variant Price", "Image Src"],
    "woocommerce": ["Name", "Description", "Categories", "Regular price", "Images"],
}


@dataclass
class Issue:
    severity: str  # "CRITICAL" | "WARNING" | "FIXED"
    code: str
    row_number: int | None
    field: str
    message: str


@dataclass
class ProcessReport:
    target_schema: str
    input_file: str
    detected_encoding: str
    detected_delimiter: str
    rows_input: int
    rows_output: int
    blank_rows_removed: int
    blank_cols_removed: int
    mapped_headers: dict[str, str]
    unmapped_headers: list[str]
    critical_count: int
    warning_count: int
    fixed_count: int
    duplicate_skus: list[str]
    diff_summary: dict[str, Any]
    chunks_written: list[str]
    elapsed_seconds: float
    issues: list[dict[str, Any]] = field(default_factory=list)


def _norm_header(name: str) -> str:
    cleaned = name.replace("\ufeff", "").replace("\xa0", " ").strip().lower()
    cleaned = re.sub(r"[\s_\-]+", " ", cleaned)
    return cleaned


def _slugify_handle(text: str) -> str:
    s = (text or "").strip().lower()
    s = re.sub(r"[^a-z0-9]+", "-", s)
    return s.strip("-") or "untitled-product"


def _parse_number(val: str) -> float | None:
    if val is None:
        return None
    s = str(val).strip()
    if not s:
        return None
    s = re.sub(r"[€£$\s]", "", s)
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s and re.match(r"^-?\d+,\d{1,2}$", s):
        s = s.replace(",", ".")
    else:
        s = s.replace(",", "")
    try:
        return float(s)
    except ValueError:
        return None


def _read_xlsx(path: Path) -> tuple[list[list[str]], str, str]:
    import openpyxl

    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    rows: list[list[str]] = []
    for row in ws.iter_rows(values_only=True):
        rows.append(["" if c is None else str(c) for c in row])
    wb.close()
    return rows, "xlsx", "xlsx"


def _detect_encoding_and_decode(raw_bytes: bytes) -> tuple[str, str]:
    if raw_bytes.startswith(b"\xef\xbb\xbf"):
        return raw_bytes.decode("utf-8-sig"), "utf-8-sig"
    for enc in ("utf-8", "cp1252", "latin-1"):
        try:
            text = raw_bytes.decode(enc)
            return text, enc
        except UnicodeDecodeError:
            continue
    return raw_bytes.decode("latin-1", errors="replace"), "latin-1-replace"


def _detect_delimiter(sample_text: str) -> str:
    lines = [
        ln for ln in sample_text.splitlines()
        if ln.strip() and re.search(r"[A-Za-z0-9]", ln)
    ][:12]
    if not lines:
        return ","
    candidates = [",", ";", "\t", "|"]
    best_delim = ","
    best_score = -1.0
    for d in candidates:
        try:
            counts = [len(next(csv.reader([ln], delimiter=d))) for ln in lines[:8]]
        except Exception:
            continue
        if not counts or max(counts) <= 1:
            continue
        modal_count = Counter(counts).most_common(1)[0][0]
        if modal_count <= 1:
            continue
        consistent_ratio = sum(1 for c in counts if c == modal_count) / len(counts)
        score = modal_count * consistent_ratio
        if score > best_score:
            best_score = score
            best_delim = d
    return best_delim


def read_tabular_file(path: Path) -> tuple[list[list[str]], str, str]:
    """Read CSV or XLSX into raw matrix of strings + detected encoding & delimiter."""
    if path.suffix.lower() in (".xlsx", ".xlsm"):
        return _read_xlsx(path)
    raw_bytes = path.read_bytes()
    text, encoding = _detect_encoding_and_decode(raw_bytes)
    delimiter = _detect_delimiter(text)
    reader = csv.reader(io.StringIO(text, newline=""), delimiter=delimiter)
    rows: list[list[str]] = []
    for row in reader:
        rows.append([cell.replace("\ufeff", "").replace("\xa0", " ").strip() for cell in row])
    return rows, encoding, delimiter


def _strip_blanks(matrix: list[list[str]]) -> tuple[list[str], list[list[str]], int, int]:
    if not matrix:
        return [], [], 0, 0
    header_idx = 0
    while header_idx < len(matrix) and all(not c.strip() for c in matrix[header_idx]):
        header_idx += 1
    if header_idx >= len(matrix):
        return [], [], len(matrix), 0

    raw_headers = matrix[header_idx]
    body_rows = matrix[header_idx + 1 :]

    max_cols = max([len(raw_headers)] + [len(r) for r in body_rows]) if body_rows else len(raw_headers)
    padded_header = raw_headers + [""] * (max_cols - len(raw_headers))
    padded_body = [r + [""] * (max_cols - len(r)) for r in body_rows]

    non_blank_body = [r for r in padded_body if any(c.strip() for c in r)]
    blank_rows_removed = len(padded_body) - len(non_blank_body) + header_idx

    keep_indices = []
    for col_i in range(max_cols):
        h_nonempty = bool(padded_header[col_i].strip())
        col_has_data = any(bool(r[col_i].strip()) for r in non_blank_body)
        if h_nonempty or col_has_data:
            keep_indices.append(col_i)
    blank_cols_removed = max_cols - len(keep_indices)

    clean_headers = [padded_header[i].strip() or f"Unnamed_{i+1}" for i in keep_indices]
    clean_body = [[r[i] for i in keep_indices] for r in non_blank_body]
    return clean_headers, clean_body, blank_rows_removed, blank_cols_removed


def _map_headers(headers: list[str], target_schema: str) -> tuple[dict[str, str], list[str], list[str]]:
    aliases = SHOPIFY_ALIASES if target_schema == "shopify" else WOO_ALIASES
    canonical_order = SHOPIFY_CANONICAL if target_schema == "shopify" else WOO_CANONICAL

    lookup: dict[str, str] = {}
    for canon, al_list in aliases.items():
        lookup[_norm_header(canon)] = canon
        for a in al_list:
            lookup[_norm_header(a)] = canon

    mapping: dict[str, str] = {}
    used_canon: set[str] = set()
    unmapped: list[str] = []
    for h in headers:
        nh = _norm_header(h)
        target = lookup.get(nh)
        if target and target not in used_canon:
            mapping[h] = target
            used_canon.add(target)
        else:
            unmapped.append(h)

    out_headers = [c for c in canonical_order if c in used_canon]
    return mapping, unmapped, out_headers


def _transform_to_records(
    headers: list[str],
    body: list[list[str]],
    mapping: dict[str, str],
    out_headers: list[str],
    unmapped: list[str],
    target_schema: str,
    issues: list[Issue],
) -> tuple[list[dict[str, str]], list[str]]:
    records: list[dict[str, str]] = []
    final_headers = list(out_headers)

    if target_schema == "shopify":
        if "Handle" not in final_headers and "Title" in final_headers:
            final_headers.insert(0, "Handle")
            issues.append(Issue("FIXED", "ADDED_HANDLE_COL", None, "Handle", "Generated missing 'Handle' column from 'Title'."))
        if "Variant Inventory Policy" in final_headers or "Variant SKU" in final_headers:
            if "Variant Inventory Policy" not in final_headers:
                final_headers.append("Variant Inventory Policy")
                issues.append(Issue("FIXED", "ADDED_INV_POLICY_COL", None, "Variant Inventory Policy", "Added missing 'Variant Inventory Policy' defaulted to 'deny' (fixes Shopify import error)."))
        if "Variant Fulfillment Service" not in final_headers and "Variant SKU" in final_headers:
            final_headers.append("Variant Fulfillment Service")
            issues.append(Issue("FIXED", "ADDED_FULFILLMENT_COL", None, "Variant Fulfillment Service", "Added missing 'Variant Fulfillment Service' defaulted to 'manual'."))

    extra_keep = [u for u in unmapped if not u.startswith("Unnamed_")]
    final_headers.extend(extra_keep)

    idx_by_src = {h: i for i, h in enumerate(headers)}
    seen_skus: Counter[str] = Counter()
    last_handle_by_title: dict[str, str] = {}

    for row_num, raw_row in enumerate(body, start=2):
        rec: dict[str, str] = {h: "" for h in final_headers}
        for src_h, canon_h in mapping.items():
            rec[canon_h] = raw_row[idx_by_src[src_h]].strip()
        for eh in extra_keep:
            rec[eh] = raw_row[idx_by_src[eh]].strip()

        if target_schema == "shopify":
            if not rec.get("Handle") and rec.get("Title"):
                t = rec["Title"]
                rec["Handle"] = last_handle_by_title.get(t) or _slugify_handle(t)
                last_handle_by_title[t] = rec["Handle"]
                issues.append(Issue("FIXED", "GENERATED_HANDLE", row_num, "Handle", f"Generated handle '{rec['Handle']}' from Title."))
            elif not rec.get("Handle"):
                issues.append(Issue("CRITICAL", "MISSING_HANDLE", row_num, "Handle", "Missing both Handle and Title."))

            if "Variant Inventory Policy" in rec:
                pol = rec["Variant Inventory Policy"].lower()
                if pol not in VALID_INVENTORY_POLICIES:
                    old_val = rec["Variant Inventory Policy"]
                    rec["Variant Inventory Policy"] = "deny"
                    issues.append(Issue("FIXED", "DEFAULT_INV_POLICY", row_num, "Variant Inventory Policy", f"Replaced invalid policy '{old_val}' with 'deny'."))

            if "Variant Fulfillment Service" in rec and not rec["Variant Fulfillment Service"]:
                rec["Variant Fulfillment Service"] = "manual"

            if "Status" in rec and rec["Status"] and rec["Status"].lower() not in VALID_SHOPIFY_STATUS:
                issues.append(Issue("WARNING", "INVALID_STATUS", row_num, "Status", f"Unrecognized status '{rec['Status']}' (expected active/draft/archived)."))

            price_field = "Variant Price"
            sku_field = "Variant SKU"
            img_field = "Image Src"
        else:
            price_field = "Regular price"
            sku_field = "SKU"
            img_field = "Images"
            if not rec.get("ID") and not rec.get("SKU"):
                issues.append(Issue("CRITICAL", "MISSING_MATCH_KEY", row_num, "ID/SKU", "Both ID and SKU missing — WooCommerce will create duplicate products instead of updating."))

        if price_field in rec and rec[price_field]:
            num = _parse_number(rec[price_field])
            if num is None:
                issues.append(Issue("CRITICAL", "INVALID_PRICE", row_num, price_field, f"Non-numeric price '{rec[price_field]}'."))
            elif num < 0:
                issues.append(Issue("CRITICAL", "NEGATIVE_PRICE", row_num, price_field, f"Negative price {num:.2f} detected."))
            else:
                formatted = f"{num:.2f}"
                if rec[price_field] != formatted:
                    issues.append(Issue("FIXED", "NORMALIZED_PRICE", row_num, price_field, f"Normalized '{rec[price_field]}' -> '{formatted}'."))
                rec[price_field] = formatted

        sku_val = rec.get(sku_field, "").strip()
        if sku_val:
            seen_skus[sku_val] += 1

        img_val = rec.get(img_field, "").strip()
        if img_val and not (img_val.startswith("http://") or img_val.startswith("https://")):
            issues.append(Issue("WARNING", "INVALID_IMAGE_URL", row_num, img_field, f"Image URL does not start with http(s)://: '{img_val[:60]}'"))

        records.append(rec)

    dup_skus = sorted([k for k, v in seen_skus.items() if v > 1])
    for sku in dup_skus[:50]:
        issues.append(Issue("WARNING", "DUPLICATE_SKU", None, "SKU", f"Duplicate SKU '{sku}' appears {seen_skus[sku]} times."))

    return records, final_headers


def _run_backup_diff(
    incoming: list[dict[str, str]],
    backup_path: Path,
    target_schema: str,
    issues: list[Issue],
) -> dict[str, Any]:
    b_matrix, _, _ = read_tabular_file(backup_path)
    b_headers, b_body, _, _ = _strip_blanks(b_matrix)
    b_map, b_unmap, b_out = _map_headers(b_headers, target_schema)
    b_records, _ = _transform_to_records(b_headers, b_body, b_map, b_out, b_unmap, target_schema, [])

    if target_schema == "shopify":
        def key_fn(r: dict[str, str]) -> str:
            return (r.get("Variant SKU") or f"{r.get('Handle','')}|{r.get('Option1 Value','')}").strip().lower()
        price_col = "Variant Price"
        match_desc = "Variant SKU / Handle+Option1"
    else:
        def key_fn(r: dict[str, str]) -> str:
            return (r.get("SKU") or r.get("ID") or "").strip().lower()
        price_col = "Regular price"
        match_desc = "SKU / ID"

    base_map = {key_fn(r): r for r in b_records if key_fn(r)}
    fields_to_guard = CRITICAL_DIFF_FIELDS[target_schema]

    matched = 0
    new_items = 0
    silent_wipes = 0
    price_drops = 0
    wiped_fields: Counter[str] = Counter()

    for idx, rec in enumerate(incoming, start=2):
        k = key_fn(rec)
        if not k or k not in base_map:
            new_items += 1
            continue
        matched += 1
        base = base_map[k]
        for fld in fields_to_guard:
            b_val = (base.get(fld) or "").strip()
            n_val = (rec.get(fld) or "").strip()
            if b_val and fld in rec and not n_val:
                silent_wipes += 1
                wiped_fields[fld] += 1
                issues.append(
                    Issue(
                        "CRITICAL",
                        "SILENT_DATA_WIPE",
                        idx,
                        fld,
                        f"Key '{k}': non-empty '{fld}' in backup would be WIPED blank on import!",
                    )
                )
        bp = _parse_number(base.get(price_col, ""))
        np = _parse_number(rec.get(price_col, ""))
        if bp and np is not None and bp > 0 and np < bp * 0.5:
            price_drops += 1
            issues.append(
                Issue(
                    "CRITICAL",
                    "LARGE_PRICE_DROP",
                    idx,
                    price_col,
                    f"Key '{k}': price drops >50% ({bp:.2f} -> {np:.2f}).",
                )
            )

    if target_schema == "woocommerce" and len(base_map) > 0 and matched == 0 and new_items > 0:
        issues.append(
            Issue(
                "CRITICAL",
                "MASS_DUPLICATE_RISK",
                None,
                "ID/SKU",
                f"0/{len(incoming)} rows matched backup keys ({match_desc})! Importing may CREATE {new_items} DUPLICATE products.",
            )
        )

    return {
        "backup_rows": len(b_records),
        "matched_rows": matched,
        "new_unmatched_rows": new_items,
        "silent_wipes_detected": silent_wipes,
        "wiped_fields": dict(wiped_fields),
        "large_price_drops_50pct": price_drops,
    }


def _write_variant_safe_chunks(
    records: list[dict[str, str]],
    headers: list[str],
    out_dir: Path,
    stem: str,
    target_schema: str,
    max_rows: int,
) -> list[str]:
    """Split records into CSV chunks <= max_rows WITHOUT breaking Handle/Parent groups."""
    out_dir.mkdir(parents=True, exist_ok=True)
    group_key = "Handle" if target_schema == "shopify" else "Parent"

    if max_rows <= 0 or len(records) <= max_rows:
        out_path = out_dir / f"{stem}_clean.csv"
        with out_path.open("w", encoding="utf-8", newline="") as f:
            w = csv.DictWriter(f, fieldnames=headers, extrasaction="ignore")
            w.writeheader()
            w.writerows(records)
        return [str(out_path)]

    groups: list[list[dict[str, str]]] = []
    buckets: dict[str, list[dict[str, str]]] = defaultdict(list)
    order: list[str] = []
    for i, r in enumerate(records):
        gk = (r.get(group_key) or "").strip().lower()
        if not gk:
            gk = f"__row_{i}"
        if gk not in buckets:
            order.append(gk)
        buckets[gk].append(r)
    for gk in order:
        groups.append(buckets[gk])

    chunks: list[list[dict[str, str]]] = []
    current: list[dict[str, str]] = []
    for grp in groups:
        if current and len(current) + len(grp) > max_rows:
            chunks.append(current)
            current = []
        current.extend(grp)
    if current:
        chunks.append(current)

    written: list[str] = []
    for idx, ch in enumerate(chunks, 1):
        out_path = out_dir / f"{stem}_clean_part{idx:02d}.csv"
        with out_path.open("w", encoding="utf-8", newline="") as f:
            w = csv.DictWriter(f, fieldnames=headers, extrasaction="ignore")
            w.writeheader()
            w.writerows(ch)
        written.append(str(out_path))
    return written


def process_catalog(
    input_path: Path,
    output_dir: Path,
    target_schema: str = "shopify",
    backup_path: Path | None = None,
    max_rows_per_chunk: int = 2500,
) -> ProcessReport:
    t0 = time.perf_counter()
    target_schema = target_schema.lower().strip()
    if target_schema not in ("shopify", "woocommerce"):
        raise ValueError(f"Unsupported target_schema: {target_schema}")

    matrix, encoding, delimiter = read_tabular_file(input_path)
    headers, body, blank_rows, blank_cols = _strip_blanks(matrix)
    issues: list[Issue] = []

    if encoding not in ("utf-8", "utf-8-sig", "xlsx"):
        issues.append(Issue("FIXED", "FIXED_ENCODING", None, "*", f"Converted legacy encoding '{encoding}' to clean UTF-8."))
    if delimiter not in (",", "xlsx"):
        issues.append(Issue("FIXED", "FIXED_DELIMITER", None, "*", f"Normalized non-standard delimiter '{repr(delimiter)}' to standard comma ','."))
    if blank_rows > 0:
        issues.append(Issue("FIXED", "REMOVED_BLANK_ROWS", None, "*", f"Removed {blank_rows} completely blank row(s)."))
    if blank_cols > 0:
        issues.append(Issue("FIXED", "REMOVED_BLANK_COLS", None, "*", f"Removed {blank_cols} empty garbage column(s)."))

    mapping, unmapped, out_headers = _map_headers(headers, target_schema)
    records, final_headers = _transform_to_records(headers, body, mapping, out_headers, unmapped, target_schema, issues)

    diff_summary: dict[str, Any] = {}
    if backup_path is not None and backup_path.exists():
        diff_summary = _run_backup_diff(records, backup_path, target_schema, issues)

    chunks = _write_variant_safe_chunks(
        records,
        final_headers,
        output_dir,
        input_path.stem,
        target_schema,
        max_rows_per_chunk,
    )

    dup_skus = [i.message for i in issues if i.code == "DUPLICATE_SKU"]
    elapsed = time.perf_counter() - t0

    report = ProcessReport(
        target_schema=target_schema,
        input_file=str(input_path),
        detected_encoding=encoding,
        detected_delimiter=delimiter,
        rows_input=len(body),
        rows_output=len(records),
        blank_rows_removed=blank_rows,
        blank_cols_removed=blank_cols,
        mapped_headers=mapping,
        unmapped_headers=[u for u in unmapped if not u.startswith("Unnamed_")],
        critical_count=sum(1 for i in issues if i.severity == "CRITICAL"),
        warning_count=sum(1 for i in issues if i.severity == "WARNING"),
        fixed_count=sum(1 for i in issues if i.severity == "FIXED"),
        duplicate_skus=dup_skus,
        diff_summary=diff_summary,
        chunks_written=chunks,
        elapsed_seconds=round(elapsed, 4),
        issues=[asdict(i) for i in issues[:500]],
    )

    report_path = output_dir / f"{input_path.stem}_report.json"
    report_path.write_text(json.dumps(asdict(report), indent=2, ensure_ascii=False), encoding="utf-8")
    return report


def main() -> int:
    parser = argparse.ArgumentParser(description="CatalogGuard: CSV/XLSX Repair, Diff Guard & Variant-Aware Splitter.")
    parser.add_argument("input_file", help="Path to messy input CSV or XLSX file")
    parser.add_argument("--target", choices=["shopify", "woocommerce"], default="shopify")
    parser.add_argument("--backup", default=None, help="Optional baseline/backup CSV or XLSX for Diff Guard")
    parser.add_argument("--out-dir", default="./out")
    parser.add_argument("--max-rows", type=int, default=2500, help="Max rows per output CSV chunk (0 = no split)")
    args = parser.parse_args()

    rep = process_catalog(
        Path(args.input_file),
        Path(args.out_dir),
        target_schema=args.target,
        backup_path=Path(args.backup) if args.backup else None,
        max_rows_per_chunk=args.max_rows,
    )
    print(f"=== CATALOGGUARD REPORT ({rep.target_schema.upper()}) ===")
    print(f"Input: {rep.input_file} | Encoding: {rep.detected_encoding} | Delimiter: {repr(rep.detected_delimiter)}")
    print(f"Rows: {rep.rows_input} -> {rep.rows_output} | Removed blank rows={rep.blank_rows_removed}, blank cols={rep.blank_cols_removed}")
    print(f"Issues: CRITICAL={rep.critical_count} | WARNING={rep.warning_count} | FIXED={rep.fixed_count}")
    if rep.diff_summary:
        print(f"Diff Guard: {rep.diff_summary}")
    print(f"Chunks written ({len(rep.chunks_written)}): {rep.chunks_written}")
    print(f"Elapsed: {rep.elapsed_seconds:.4f}s")
    return 0


if __name__ == "__main__":
    sys.exit(main())
