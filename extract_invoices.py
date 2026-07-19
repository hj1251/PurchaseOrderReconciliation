#!/usr/bin/env python3
"""
Invoice Extractor
------------------
Scans a folder of invoices (PDF or image, digital or scanned) and uses the
OpenAI API to extract structured data (vendor, invoice number, dates, PO
reference, line items, taxes, totals, etc.), then writes everything to an
Excel file (one row per line item).

Usage:
    pip install -r requirements.txt
    export OPENAI_API_KEY="sk-..."   # Windows PowerShell: $env:OPENAI_API_KEY="sk-..."
    python extract_invoices.py --input "invoices" --output "invoices_extracted.xlsx"

Running it with no arguments also works: it defaults to reading from
~/Desktop/invoice and writing to ~/Desktop/invoices_extracted.xlsx
"""

import argparse
import json
import logging
import os
import sys
import time
from pathlib import Path
from typing import Any

from openai import OpenAI
import pandas as pd

# ---------------------------------------------------------------------------
# Config
# ---------------------------------------------------------------------------

MODEL = "gpt-5.5"                  # gpt-5.6-sol is still limited-preview and returns a
                                    # 404 on most accounts — gpt-5.5 is the current
                                    # generally-available flagship. Switch back to
                                    # "gpt-5.6-sol" once OpenAI opens it up broadly.
MAX_RETRIES = 3
RETRY_BACKOFF_SECONDS = 5

SUPPORTED_EXTENSIONS = {".pdf", ".png", ".jpg", ".jpeg", ".webp"}
IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".webp"}

EXTRACTION_PROMPT = """You are given an invoice document (PDF or image). Carefully read the entire \
document, including any tables, and extract all available fields as JSON matching \
the provided schema. Rules:
- If a field is not present in the document, set it to null — never invent values.
- Extract EVERY line item row from the invoice table, in order.
- Numbers should be plain numbers (no currency symbols or thousands separators).
- If the document is not an invoice at all, still return valid JSON with line_items \
as an empty array and put an explanation in `notes`.
"""

# Structured Outputs schema (Responses API, strict mode). Strict mode requires every
# property to be listed under "required" — optional fields use a ["type", "null"] union
# instead of being omitted.
INVOICE_SCHEMA = {
    "type": "object",
    "additionalProperties": False,
    "properties": {
        "vendor_name": {"type": ["string", "null"]},
        "vendor_address": {"type": ["string", "null"]},
        "bill_to_name": {"type": ["string", "null"]},
        "bill_to_address": {"type": ["string", "null"]},
        "invoice_number": {"type": ["string", "null"]},
        "invoice_date": {"type": ["string", "null"], "description": "Prefer YYYY-MM-DD; if the format is ambiguous, keep it as printed on the invoice"},
        "due_date": {"type": ["string", "null"]},
        "po_reference": {"type": ["string", "null"], "description": "PO number / purchase order reference"},
        "order_number": {"type": ["string", "null"]},
        "currency": {"type": ["string", "null"]},
        "subtotal": {"type": ["number", "null"]},
        "tax_amount": {"type": ["number", "null"]},
        "shipping_amount": {"type": ["number", "null"]},
        "total_amount": {"type": ["number", "null"]},
        "line_items": {
            "type": "array",
            "items": {
                "type": "object",
                "additionalProperties": False,
                "properties": {
                    "sku": {"type": ["string", "null"]},
                    "description": {"type": ["string", "null"]},
                    "quantity": {"type": ["number", "null"]},
                    "unit_price": {"type": ["number", "null"]},
                    "amount": {"type": ["number", "null"]},
                },
                "required": ["sku", "description", "quantity", "unit_price", "amount"],
            },
        },
        "notes": {"type": ["string", "null"], "description": "Anything unusual, ambiguous, or that could not be confidently extracted"},
    },
    "required": [
        "vendor_name", "vendor_address", "bill_to_name", "bill_to_address",
        "invoice_number", "invoice_date", "due_date", "po_reference", "order_number",
        "currency", "subtotal", "tax_amount", "shipping_amount", "total_amount",
        "line_items", "notes",
    ],
}

logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
log = logging.getLogger("invoice_extractor")


def upload_file(client: OpenAI, file_path: Path) -> str:
    """Upload a file to OpenAI and return its file_id."""
    with open(file_path, "rb") as f:
        uploaded = client.files.create(file=f, purpose="user_data")
    return uploaded.id


def build_input_content(file_path: Path, file_id: str) -> list[dict[str, Any]]:
    """Build the Responses API input content blocks for a given invoice file."""
    ext = file_path.suffix.lower()
    if ext in IMAGE_EXTENSIONS:
        file_block = {"type": "input_image", "file_id": file_id}
    else:
        file_block = {"type": "input_file", "file_id": file_id}
    return [file_block, {"type": "input_text", "text": EXTRACTION_PROMPT}]


def extract_invoice(client: OpenAI, file_path: Path) -> dict[str, Any]:
    """Upload the file, call the OpenAI API, and return the extracted invoice dict."""
    file_id = upload_file(client, file_path)

    last_err = None
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            response = client.responses.create(
                model=MODEL,
                input=[{"role": "user", "content": build_input_content(file_path, file_id)}],
                text={
                    "format": {
                        "type": "json_schema",
                        "name": "invoice_extraction",
                        "schema": INVOICE_SCHEMA,
                        "strict": True,
                    }
                },
            )
            return json.loads(response.output_text)
        except Exception as e:  # noqa: BLE001
            last_err = e
            log.warning("Attempt %d/%d failed for %s: %s", attempt, MAX_RETRIES, file_path.name, e)
            if attempt < MAX_RETRIES:
                time.sleep(RETRY_BACKOFF_SECONDS * attempt)
    raise RuntimeError(f"Failed after {MAX_RETRIES} attempts: {last_err}")


def flatten_to_rows(file_path: Path, invoice: dict[str, Any]) -> list[dict[str, Any]]:
    """Turn one extracted invoice dict into one-row-per-line-item records."""
    header_fields = {
        "source_file": file_path.name,
        "vendor_name": invoice.get("vendor_name"),
        "vendor_address": invoice.get("vendor_address"),
        "bill_to_name": invoice.get("bill_to_name"),
        "bill_to_address": invoice.get("bill_to_address"),
        "invoice_number": invoice.get("invoice_number"),
        "invoice_date": invoice.get("invoice_date"),
        "due_date": invoice.get("due_date"),
        "po_reference": invoice.get("po_reference"),
        "order_number": invoice.get("order_number"),
        "currency": invoice.get("currency"),
        "subtotal": invoice.get("subtotal"),
        "tax_amount": invoice.get("tax_amount"),
        "shipping_amount": invoice.get("shipping_amount"),
        "total_amount": invoice.get("total_amount"),
        "notes": invoice.get("notes"),
    }

    line_items = invoice.get("line_items") or []
    if not line_items:
        return [{**header_fields, "sku": None, "description": None, "quantity": None,
                  "unit_price": None, "line_amount": None}]

    rows = []
    for item in line_items:
        rows.append({
            **header_fields,
            "sku": item.get("sku"),
            "description": item.get("description"),
            "quantity": item.get("quantity"),
            "unit_price": item.get("unit_price"),
            "line_amount": item.get("amount"),
        })
    return rows


def main():
    parser = argparse.ArgumentParser(description="Extract structured data from invoice PDFs/images using OpenAI.")
    parser.add_argument("--input", default="~/Desktop/invoice", help="Folder containing invoice files")
    parser.add_argument("--output", default="~/Desktop/invoices_extracted.xlsx", help="Output Excel file path")
    parser.add_argument("--raw-json-dir", default=None, help="Optional folder to dump raw extracted JSON per invoice, for debugging")
    args = parser.parse_args()

    input_dir = Path(args.input).expanduser()
    output_path = Path(args.output).expanduser()
    raw_json_dir = Path(args.raw_json_dir).expanduser() if args.raw_json_dir else None
    if raw_json_dir:
        raw_json_dir.mkdir(parents=True, exist_ok=True)

    api_key = os.environ.get("OPENAI_API_KEY")
    if not api_key:
        log.error("Environment variable OPENAI_API_KEY is not set.")
        sys.exit(1)

    if not input_dir.is_dir():
        log.error("Input folder not found: %s", input_dir)
        sys.exit(1)

    files = sorted(
        p for p in input_dir.iterdir()
        if p.is_file() and p.suffix.lower() in SUPPORTED_EXTENSIONS
    )
    if not files:
        log.warning("No supported invoice files (%s) found in %s", ", ".join(SUPPORTED_EXTENSIONS), input_dir)
        sys.exit(0)

    log.info("Found %d invoice file(s) in %s", len(files), input_dir)

    client = OpenAI(api_key=api_key)

    all_rows: list[dict[str, Any]] = []
    errors: list[dict[str, str]] = []

    for i, file_path in enumerate(files, start=1):
        log.info("[%d/%d] Processing %s", i, len(files), file_path.name)
        try:
            invoice = extract_invoice(client, file_path)
            if raw_json_dir:
                (raw_json_dir / f"{file_path.stem}.json").write_text(
                    json.dumps(invoice, ensure_ascii=False, indent=2), encoding="utf-8"
                )
            rows = flatten_to_rows(file_path, invoice)
            all_rows.extend(rows)
        except Exception as e:  # noqa: BLE001
            log.error("Failed to process %s: %s", file_path.name, e)
            errors.append({"source_file": file_path.name, "error": str(e)})

    if not all_rows:
        log.error("No invoices were successfully processed.")
        sys.exit(1)

    df = pd.DataFrame(all_rows)
    column_order = [
        "source_file", "vendor_name", "vendor_address", "bill_to_name", "bill_to_address",
        "invoice_number", "invoice_date", "due_date", "po_reference", "order_number",
        "sku", "description", "quantity", "unit_price", "line_amount",
        "currency", "subtotal", "tax_amount", "shipping_amount", "total_amount", "notes",
    ]
    df = df[[c for c in column_order if c in df.columns]]

    output_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Line Items", index=False)
        if errors:
            pd.DataFrame(errors).to_excel(writer, sheet_name="Errors", index=False)

    log.info("Done. Wrote %d row(s) to %s", len(df), output_path)
    if errors:
        log.warning("%d file(s) failed — see the 'Errors' sheet.", len(errors))


if __name__ == "__main__":
    main()