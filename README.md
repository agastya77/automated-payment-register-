# Payment Advice Register Builder (v8)

Batch-extract every payment advice PDF in a folder into a single, structured Excel register — no regex, no LLM, no manual work.

![Python](https://img.shields.io/badge/Python-3.10+-blue) ![CPU Only](https://img.shields.io/badge/CPU-only-green) ![No LLM](https://img.shields.io/badge/LLM-not%20required-green)

---

## How it works

| Step | What happens |
|------|-------------|
| 01 | **Dual PDF read** — pdfplumber geometry pass + plain-text fallback pass, merged together |
| 02 | **Header KV extraction** — words grouped by Y position; left = label, right = value, pure geometry |
| 03 | **Two-stage classifier** — exact alias table first (200+ entries, instant), then cosine similarity via `all-MiniLM-L6-v2` as fallback |
| 04 | **Invoice table parse** — header row classified same as KV labels; footer "Total" row captured separately |
| 05 | **Amount fallbacks** — if `total_invoice_amount` or `total_tds` not found, computed by summing line items |
| 06 | **Validate & write** — line item sums cross-checked against document totals; output written to Excel |

> **v8 — TDS Fallback**
> When a payment advice has no dedicated "Total TDS" header field and no footer total row in the table, `total_tds` is automatically computed by summing the `tds_amount` column across every individual line item. Ensures TDS is never left blank just because the PDF omits a summary line.

---

## Setup

```bash
pip install pdfplumber sentence-transformers openpyxl scikit-learn numpy
```

> The embedding model (`all-MiniLM-L6-v2`) is ~90 MB, downloaded automatically on first run. Runs fully on CPU — no GPU needed.

---

## Usage

```bash
# Basic
python build_register_v8.py --input ./pdfs --output payment_register.xlsx

# With custom similarity threshold
python build_register_v8.py --input ./pdfs --output payment_register.xlsx --threshold 0.45
```

| Argument | Description |
|----------|-------------|
| `--input` | Required. Folder containing `.pdf` files |
| `--output` | Output `.xlsx` filename (default: `payment_register.xlsx`) |
| `--threshold` | Similarity cutoff 0–1 (default: `0.50`). Lower = more lenient |

---

## Canonical output columns

These fields are always present. Any that couldn't be extracted are written as `NULL`.

| Field | Description |
|-------|-------------|
| `payment_advice_no` | Payment advice / voucher / doc reference number |
| `payment_date` | Date the payment was made |
| `payment_mode` | NEFT / RTGS / IMPS / UPI / Cheque etc. |
| `reference_no` | UTR, transaction ID, cheque number |
| `vendor_name` | Payee / supplier / beneficiary name |
| `vendor_bank` | Beneficiary bank name |
| `vendor_account_no` | Beneficiary bank account number |
| `vendor_ifsc` | IFSC / SWIFT code |
| `vendor_pan` | Vendor PAN number |
| `vendor_gstin` | Vendor GST registration number |
| `payer_company` | Issuing / paying company name |
| `tds_section` | TDS section (194C, 194J, 194Q …) |
| `total_invoice_amount` | Gross invoice total — summed from line items if not stated |
| `total_tds` | Total TDS deducted — summed from line items if not stated |
| `net_amount_paid` | Final amount transferred to the vendor |
| `currency` | Payment currency (INR, USD …) |

---

## Per-invoice line item columns

| Field | Description |
|-------|-------------|
| `invoice_no` | Invoice / bill reference number |
| `invoice_date` | Invoice date |
| `description` | Particulars / narration / service description |
| `invoice_amount` | Gross amount of this invoice |
| `tds_amount` | TDS deducted on this invoice |
| `net_amount` | Net payable for this invoice |
| `gst_amount` | GST / IGST / CGST+SGST on this invoice |
| `hsn_sac` | HSN or SAC code |
| `quantity` | Units / qty |
| `rate` | Unit price / rate |

---

## Excel output sheets

| Sheet | Contents |
|-------|----------|
| **Payment Register** | One row per payment advice. All canonical fields + any extra fields found in that PDF |
| **Line Items** | One row per invoice line, linked back to the parent payment advice |
| **Needs Review** | Records where sums don't match totals or required fields are missing |
| **New Columns Log** | Every unrecognised label — original name, generated column name, value, similarity score |

---

## Extending the alias tables

The fastest way to teach the tool a new label. Add one line to `HEADER_ALIASES` or `TABLE_ALIASES` at the top of the script:

```python
HEADER_ALIASES: dict[str, str] = {
    # ... existing entries ...

    # Add your label exactly as it appears in the PDF, lower-cased:
    "payment voucher no": "payment_advice_no",
    "net transfer amount": "net_amount_paid",
}
```

> **Tip:** Check the *New Columns Log* sheet after a run — any unrecognised label with a similarity score above `0.40` is a good candidate to add as an alias.

---

## Dependencies

| Package | Purpose |
|---------|---------|
| `pdfplumber` | PDF geometry extraction — tables, words, bounding boxes |
| `sentence-transformers` | Local CPU embedding model for semantic field matching |
| `scikit-learn` | Cosine similarity computation |
| `numpy` | Array operations for embedding vectors |
| `openpyxl` | Excel workbook creation and formatting |

---

*Python 3.10+ · CPU only · No LLM*
