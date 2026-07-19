#!/usr/bin/env python3
"""
Invoice Reconciliation
-----------------------
Compares the extracted invoice results (from extract_invoices_openai.py,
the "Line Items" sheet) against an existing reference file (db.xlsx) and
flags exactly where they disagree: missing/extra line items (e.g. a
delivery fee that only appears on one side), quantity mismatches, price
mismatches, amount mismatches, and header-level mismatches (vendor name,
subtotal, tax, total).

Both input files are expected to have (at least) these columns:
    vendor_name, order_number, sku, description, quantity, unit_price,
    line_amount, currency, subtotal, tax_amount, total_amount
One row per line item; header fields (vendor_name, currency, subtotal,
tax_amount, total_amount) repeat on every row belonging to the same order.

Usage:
    pip install pandas openpyxl
    python compare_invoices.py --extracted "invoices_extracted.xlsx" --db "db.xlsx" --output "comparison_result.xlsx"
"""

import argparse
import difflib
import logging
from pathlib import Path
from typing import Any, Optional

import pandas as pd

logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
log = logging.getLogger("compare_invoices")

HEADER_FIELDS = ["vendor_name", "currency", "subtotal", "tax_amount", "total_amount"]
NUMERIC_HEADER_FIELDS = ["subtotal", "tax_amount", "total_amount"]
LINE_NUMERIC_FIELDS = ["quantity", "unit_price", "line_amount"]

DESCRIPTION_SIMILARITY_THRESHOLD = 0.75  # 0-1, used when SKU can't be used to match


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def normalize_text(value: Any) -> str:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    return str(value).strip().lower()


def to_number(value: Any) -> Optional[float]:
    if value is None or (isinstance(value, float) and pd.isna(value)) or value == "":
        return None
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def numbers_differ(a: Any, b: Any, tolerance: float) -> bool:
    na, nb = to_number(a), to_number(b)
    if na is None and nb is None:
        return False
    if na is None or nb is None:
        return True  # one side has a value, the other doesn't
    return abs(na - nb) > tolerance


def fmt(value: Any) -> str:
    if value is None or (isinstance(value, float) and pd.isna(value)) or value == "":
        return "(blank)"
    return str(value)


def load_orders(df: pd.DataFrame, label: str) -> dict[str, dict[str, Any]]:
    """Group a line-items dataframe by order_number.

    Returns {order_number: {"header": {...}, "lines": [ {...}, ... ]}}
    """
    orders: dict[str, dict[str, Any]] = {}
    df = df.copy()
    df["order_number"] = df["order_number"].apply(lambda v: normalize_text(v))

    for order_number, group in df.groupby("order_number"):
        if order_number == "":
            log.warning("[%s] Skipping %d row(s) with a blank order_number", label, len(group))
            continue
        header = {}
        for field in HEADER_FIELDS:
            if field in group.columns:
                non_null = group[field].dropna()
                header[field] = non_null.iloc[0] if len(non_null) else None
            else:
                header[field] = None

        lines = []
        for _, row in group.iterrows():
            lines.append({
                "sku": row.get("sku"),
                "description": row.get("description"),
                "quantity": row.get("quantity"),
                "unit_price": row.get("unit_price"),
                "line_amount": row.get("line_amount"),
                "source_file": row.get("source_file") if "source_file" in group.columns else None,
            })
        orders[order_number] = {"header": header, "lines": lines}
    return orders


def match_line_items(ext_lines: list[dict], db_lines: list[dict]) -> list[dict]:
    """Match extracted line items against db line items within one order.

    Returns a list of match records, each tagged with match_type:
    MATCHED / EXTRA_IN_EXTRACTED / MISSING_IN_EXTRACTED
    """
    ext_remaining = list(enumerate(ext_lines))
    db_remaining = list(enumerate(db_lines))
    matches = []

    # Pass 1: exact SKU match (case-insensitive, stripped)
    for ei, erow in list(ext_remaining):
        esku = normalize_text(erow.get("sku"))
        if not esku:
            continue
        for di, drow in list(db_remaining):
            dsku = normalize_text(drow.get("sku"))
            if dsku and dsku == esku:
                matches.append({"ext": erow, "db": drow, "match_type": "MATCHED", "matched_on": "sku"})
                ext_remaining.remove((ei, erow))
                db_remaining.remove((di, drow))
                break

    # Pass 2: fuzzy description match for whatever's left (handles things like
    # "Delivery Fee" vs "Shipping / Delivery Charge")
    for ei, erow in list(ext_remaining):
        edesc = normalize_text(erow.get("description"))
        if not edesc:
            continue
        best_score, best_di, best_drow = 0.0, None, None
        for di, drow in db_remaining:
            ddesc = normalize_text(drow.get("description"))
            if not ddesc:
                continue
            score = difflib.SequenceMatcher(None, edesc, ddesc).ratio()
            if score > best_score:
                best_score, best_di, best_drow = score, di, drow
        if best_drow is not None and best_score >= DESCRIPTION_SIMILARITY_THRESHOLD:
            matches.append({"ext": erow, "db": best_drow, "match_type": "MATCHED", "matched_on": f"description ({best_score:.0%} similar)"})
            ext_remaining = [(i, r) for i, r in ext_remaining if i != ei]
            db_remaining = [(i, r) for i, r in db_remaining if i != best_di]

    # Whatever's left on either side is unmatched
    for _, erow in ext_remaining:
        matches.append({"ext": erow, "db": None, "match_type": "EXTRA_IN_EXTRACTED", "matched_on": None})
    for _, drow in db_remaining:
        matches.append({"ext": None, "db": drow, "match_type": "MISSING_IN_EXTRACTED", "matched_on": None})

    return matches


# ---------------------------------------------------------------------------
# Main comparison
# ---------------------------------------------------------------------------

def compare(extracted_df: pd.DataFrame, db_df: pd.DataFrame, tolerance: float) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    ext_orders = load_orders(extracted_df, "extracted")
    db_orders = load_orders(db_df, "db")

    all_order_numbers = sorted(set(ext_orders) | set(db_orders))

    summary_rows = []
    line_rows = []
    header_rows = []

    for order_number in all_order_numbers:
        ext = ext_orders.get(order_number)
        db = db_orders.get(order_number)
        issues: list[str] = []

        if ext is None:
            summary_rows.append({
                "order_number": order_number, "source_file": "",
                "status": "MISSING_IN_EXTRACTED",
                "issue_count": 1, "issues": "Order exists in db.xlsx but was not found in the extracted results.",
            })
            continue

        # Collect the source file(s) this order came from, for easy tracing back
        # to the original PDF/image.
        source_files = sorted({
            str(line.get("source_file")) for line in ext["lines"]
            if line.get("source_file") not in (None, "")
        })
        source_file_str = ", ".join(source_files)

        if db is None:
            summary_rows.append({
                "order_number": order_number, "source_file": source_file_str,
                "status": "MISSING_IN_DB",
                "issue_count": 1, "issues": "Order exists in the extracted results but was not found in db.xlsx.",
            })
            continue

        # --- Header comparison ---
        header_row = {"order_number": order_number}
        for field in HEADER_FIELDS:
            ev, dv = ext["header"].get(field), db["header"].get(field)
            if field in NUMERIC_HEADER_FIELDS:
                mismatch = numbers_differ(ev, dv, tolerance)
            else:
                mismatch = normalize_text(ev) != normalize_text(dv)
            header_row[f"{field}_extracted"] = ev
            header_row[f"{field}_db"] = dv
            header_row[f"{field}_match"] = not mismatch
            if mismatch:
                issues.append(f"{field} mismatch: extracted={fmt(ev)} vs db={fmt(dv)}")
        header_rows.append(header_row)

        # --- Line item comparison ---
        line_matches = match_line_items(ext["lines"], db["lines"])
        for m in line_matches:
            erow, drow, mtype = m["ext"], m["db"], m["match_type"]
            row_out = {
                "order_number": order_number,
                "match_type": mtype,
                "matched_on": m["matched_on"],
                "source_file": (erow or {}).get("source_file"),
                "sku_extracted": (erow or {}).get("sku"),
                "sku_db": (drow or {}).get("sku"),
                "description_extracted": (erow or {}).get("description"),
                "description_db": (drow or {}).get("description"),
            }
            for field in LINE_NUMERIC_FIELDS:
                ev = (erow or {}).get(field)
                dv = (drow or {}).get(field)
                row_out[f"{field}_extracted"] = ev
                row_out[f"{field}_db"] = dv
                if mtype == "MATCHED":
                    mismatch = numbers_differ(ev, dv, tolerance)
                    row_out[f"{field}_match"] = not mismatch
                    if mismatch:
                        issues.append(
                            f"[{fmt((erow or drow or {}).get('sku')) or fmt((erow or drow or {}).get('description'))}] "
                            f"{field} mismatch: extracted={fmt(ev)} vs db={fmt(dv)}"
                        )
                else:
                    row_out[f"{field}_match"] = None
            line_rows.append(row_out)

            if mtype == "EXTRA_IN_EXTRACTED":
                desc = erow.get("description") or erow.get("sku") or "(no description)"
                issues.append(f"Extra line item in extracted (not in db): '{desc}' (line_amount={fmt(erow.get('line_amount'))})")
            elif mtype == "MISSING_IN_EXTRACTED":
                desc = drow.get("description") or drow.get("sku") or "(no description)"
                issues.append(f"Line item in db missing from extracted: '{desc}' (line_amount={fmt(drow.get('line_amount'))})")

        status = "MATCH" if not issues else "MISMATCH"
        summary_rows.append({
            "order_number": order_number,
            "source_file": source_file_str,
            "status": status,
            "issue_count": len(issues),
            "issues": " | ".join(issues) if issues else "",
        })

    summary_df = pd.DataFrame(summary_rows).sort_values(
        by=["status", "order_number"],
        key=lambda col: col if col.name != "status" else col.map({"MISMATCH": 0, "MISSING_IN_DB": 1, "MISSING_IN_EXTRACTED": 2, "MATCH": 3}),
    )
    # Put source_file right after order_number for readability
    cols = ["order_number", "source_file", "status", "issue_count", "issues"]
    summary_df = summary_df[[c for c in cols if c in summary_df.columns]]
    line_df = pd.DataFrame(line_rows)
    header_df = pd.DataFrame(header_rows)
    return summary_df, line_df, header_df


def main():
    parser = argparse.ArgumentParser(description="Reconcile extracted invoice data against a reference db.xlsx")
    parser.add_argument("--extracted", default="invoices_extracted.xlsx", help="Path to the extraction output (from extract_invoices_openai.py)")
    parser.add_argument("--extracted-sheet", default="Line Items", help="Sheet name in the extracted file")
    parser.add_argument("--db", default="db.xlsx", help="Path to the reference file to compare against")
    parser.add_argument("--db-sheet", default=0, help="Sheet name (or index) in db.xlsx")
    parser.add_argument("--output", default="comparison_result.xlsx", help="Where to write the comparison result")
    parser.add_argument("--tolerance", type=float, default=0.01, help="Numeric tolerance for quantity/price/amount comparisons")
    args = parser.parse_args()

    extracted_path = Path(args.extracted).expanduser()
    db_path = Path(args.db).expanduser()
    output_path = Path(args.output).expanduser()

    if not extracted_path.is_file():
        log.error("Extracted results file not found: %s", extracted_path)
        return
    if not db_path.is_file():
        log.error("db file not found: %s", db_path)
        return

    log.info("Loading extracted results from %s", extracted_path)
    extracted_df = pd.read_excel(extracted_path, sheet_name=args.extracted_sheet)
    log.info("Loading db from %s", db_path)
    db_df = pd.read_excel(db_path, sheet_name=args.db_sheet)

    required_cols = {"order_number", "sku", "description", "quantity", "unit_price", "line_amount"}
    for name, df in [("extracted", extracted_df), ("db", db_df)]:
        missing = required_cols - set(df.columns)
        if missing:
            log.error("%s file is missing required column(s): %s", name, ", ".join(sorted(missing)))
            return

    summary_df, line_df, header_df = compare(extracted_df, db_df, args.tolerance)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        summary_df.to_excel(writer, sheet_name="Order Summary", index=False)
        line_df.to_excel(writer, sheet_name="Line Item Comparison", index=False)
        header_df.to_excel(writer, sheet_name="Header Comparison", index=False)

    n_total = len(summary_df)
    n_mismatch = (summary_df["status"] != "MATCH").sum()
    log.info("Done. %d order(s) compared, %d with issues. Wrote %s", n_total, n_mismatch, output_path)


if __name__ == "__main__":
    main()