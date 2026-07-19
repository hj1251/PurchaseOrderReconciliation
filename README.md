# Purchase Order Reconciliation

Extracts structured data from invoice PDFs/images with an LLM, then reconciles the result against a reference export (e.g. from an ERP) to flag exactly where they disagree — missing/extra line items, quantity mismatches, price mismatches, header-level mismatches (vendor, subtotal, tax, total).

---

## The full intended pipeline

This project automates the middle of a larger invoice-to-payment flow:

```text
1. Monitor invoice mailbox           [Power Automate — not in this repo]
   Watch for new email → save PDF attachments to a folder
        ↓
2. Extract invoice data               extract_invoices.py
   Read each PDF/image, pull out vendor, PO number, line items, totals, etc.
        ↓
3. Validate it's actually an invoice   extract_invoices.py
   Non-invoice documents (T&Cs, policy schedules, receipts) are flagged via
   the `notes` field / empty line_items instead of being force-fit into the data
        ↓
4. Load reference data                (manual export today)
   e.g. a Purchase Order / GRN export from the ERP (Access Dimension) — db.xlsx
        ↓
5. Match & reconcile                   compare_invoices.py
   Compare extracted vs. reference line-by-line and header-by-header
        ↓
   ┌─ Match ──────→ 6. Post invoice to ERP     [not in this repo]
   └─ Mismatch ───→ 7. Manual review, resolve, post status back to ERP   [not in this repo]
```

**What's built here**: steps 2, 3, and 5 — turning a folder of invoice files into structured data, and reconciling that data against a reference file. **Steps 1, 6, and 7 are not implemented in this repo.** Step 1 (watching the mailbox and saving attachments) is intended to run as a Power Automate flow — that flow itself isn't exported/versioned here, so `invoices/` in this repo is simply what that step would have produced: a folder of already-downloaded invoice files. Steps 6-7 (writing the outcome back to the ERP) are still a manual step today.

---

## What's in this repo

- **`extract_invoices.py`** — reads every file in `invoices/`, sends each to OpenAI (Responses API with a strict JSON schema) to extract vendor, invoice number, dates, PO/order reference, line items, tax, totals, etc., and writes one row per line item to an Excel file.
- **`compare_invoices.py`** — reconciles that extracted output against a reference file (`db.xlsx`), grouped by `order_number`. Line items are matched first by exact SKU, then by fuzzy description matching (`difflib`) for cases like "Delivery Fee" vs. "Shipping / Delivery Charge" — since a real vendor invoice and a real ERP export rarely use identical wording for the same line. Produces a 3-sheet Excel report: an order-level summary, a line-item-by-line-item comparison, and a header-field comparison.
- **`invoices/`** — real sample invoice files (mine — a mix of genuine invoices, receipts, and a couple of non-invoice documents included on purpose, to test that step 3 doesn't misclassify them).
- **`db.xlsx`** — a small hand-built reference file standing in for a real ERP export, used to demo the reconciliation step.
- **`invoices_extracted.xlsx`**, **`comparison_result.xlsx`** — example outputs from running the two scripts against the sample data above, included so you can see the shape of the output without running anything.

---

## Setup

```bash
python -m venv venv && source venv/bin/activate
pip install -r requirements.txt
export OPENAI_API_KEY="sk-..."   # Windows PowerShell: $env:OPENAI_API_KEY="sk-..."
```

## Usage

**1. Extract data from invoices:**

```bash
python extract_invoices.py --input invoices --output invoices_extracted.xlsx
```

Running with no arguments defaults to `~/Desktop/invoice` → `~/Desktop/invoices_extracted.xlsx`, so it can be pointed straight at wherever a mailbox-monitoring flow (e.g. Power Automate) is already dropping files, without needing to specify paths every time.

For debugging, `--raw-json-dir some_folder` dumps the raw extracted JSON per invoice, so you can see exactly what the model returned before it gets flattened into rows.

**2. Reconcile against the reference file:**

```bash
python compare_invoices.py --extracted invoices_extracted.xlsx --db db.xlsx --output comparison_result.xlsx
```

Both input files need at minimum these columns: `order_number, sku, description, quantity, unit_price, line_amount, currency, subtotal, tax_amount, total_amount` (one row per line item; header-level fields repeat on every row of the same order). `--tolerance` (default `0.01`) controls how much a number can differ before it's flagged as a mismatch, to absorb floating-point/rounding noise.

---

## Output format

`invoices_extracted.xlsx` — sheet **Line Items** (one row per line item, plus `source_file` so every row traces back to the original PDF), and sheet **Errors** if any file failed to process.

`comparison_result.xlsx` — three sheets:
- **Order Summary**: one row per order, `status` (`MATCH` / `MISMATCH` / `MISSING_IN_DB` / `MISSING_IN_EXTRACTED`), and a plain-English `issues` column listing everything that didn't line up.
- **Line Item Comparison**: every line item from both sides, tagged `MATCHED` / `EXTRA_IN_EXTRACTED` / `MISSING_IN_EXTRACTED`, with the extracted and reference values side by side.
- **Header Comparison**: vendor/currency/subtotal/tax/total, extracted vs. reference, per order.

---

## Notes

- Line items with no `order_number` on either side are skipped with a warning rather than silently dropped — they can't be reconciled without something to group them by.
- The extraction model defaults to `gpt-5.5` (see `MODEL` in `extract_invoices.py`) — swap in a cheaper model there if extraction cost matters more than squeezing out the last bit of accuracy on unusual layouts.
- Non-invoice files (e.g. terms & conditions, a policy schedule) aren't rejected outright — they come back with an empty `line_items` array and an explanation in `notes`, so step 3 (validation) is really "did this produce a real invoice shape," checked by looking at that output rather than a separate pass/fail gate.
