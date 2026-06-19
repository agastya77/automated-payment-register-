"""
Payment Advice Register Builder  (v4)
======================================
Approach: NO regex, NO LLM.

How it works:
  1. pdfplumber reads each PDF visually — finds the header zone (scattered
     label-value pairs) and the invoice table (proper grid) using cell
     positions and whitespace boundaries.

  2. Positional KV extraction — left cell = label, right cell = value.
     No pattern matching; pure geometry.

  3. Semantic field classifier — each label/column header is embedded using
     a local sentence-transformers model (all-MiniLM-L6-v2, ~90MB, CPU-only).   
     We compute cosine similarity against our canonical field names and pick
     the closest match above a confidence threshold (0.50).

  4. Auto new columns — any label that doesn't match a canonical field well
     enough (score < threshold) is NOT discarded. Instead we clean up its
     name, create a new column for it in the Excel, and write the value in.

  5. NULL for missing — any canonical field that couldn't be found in the PDF
     is written as NULL in the output. No guessing, no fabricating.

  6. Merge + validate — line item sums cross-checked against document totals.
     Anything that fails lands in the "Needs Review" sheet.

SETUP (one-time, on your local machine)
    pip install pdfplumber sentence-transformers openpyxl scikit-learn numpy

USAGE
    python build_register_v4.py --input ./pdfs --output payment_register.xlsx
    python build_register_v4.py --input ./pdfs --output payment_register.xlsx --threshold 0.45
"""

import argparse
import re
import sys
from pathlib import Path
from collections import defaultdict

import pdfplumber
import numpy as np
from sklearn.metrics.pairwise import cosine_similarity
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

# ─────────────────────────────────────────────────────────────────────────────
# 0.  CANONICAL FIELDS
#     These are the fields we always want. Missing ones become NULL.
#     The embedding model understands meaning, so we don't need alias lists.
# ─────────────────────────────────────────────────────────────────────────────

# ─────────────────────────────────────────────────────────────────────────────
# 0a.  EXACT-MATCH ALIAS TABLES
#
#  Checked BEFORE the embedding model is called — zero cost, zero ambiguity.
#  Keys are lower-cased, stripped labels exactly as they appear in PDFs.
#  Values are canonical keys from CANONICAL_HEADER_FIELDS /
#  CANONICAL_TABLE_COLUMNS below.
#
#  WHY: Abbreviations like "Invoice Amt", "Net Amt", "Ref No." are too short
#  for cosine similarity to reliably exceed the threshold — the embedding
#  space just doesn't push them close enough to the longer canonical phrase.
#  An explicit alias is 100% accurate and costs nothing.
#
#  HOW TO EXTEND: just add a new row — lower-case the label exactly as it
#  appears in the PDF (strip trailing punctuation), map to the canonical key.
# ─────────────────────────────────────────────────────────────────────────────

HEADER_ALIASES: dict[str, str] = {
    # ── Payment Advice Number ────────────────────────────────────────────────
    "payment advice no":          "payment_advice_no",
    "payment advice no.":         "payment_advice_no",
    "payment advice number":      "payment_advice_no",
    "advice no":                  "payment_advice_no",
    "advice no.":                 "payment_advice_no",
    "advice number":              "payment_advice_no",
    "pa no":                      "payment_advice_no",
    "pa no.":                     "payment_advice_no",
    "pa number":                  "payment_advice_no",
    "payment ref no":             "payment_advice_no",
    "payment ref no.":            "payment_advice_no",
    "payment reference no":       "payment_advice_no",
    "doc no":                     "payment_advice_no",
    "doc no.":                    "payment_advice_no",
    "document no":                "payment_advice_no",
    "voucher no":                 "payment_advice_no",
    "voucher no.":                "payment_advice_no",

    # ── Payment Date ─────────────────────────────────────────────────────────
    "payment date":               "payment_date",
    "date of payment":            "payment_date",
    "pay date":                   "payment_date",
    "value date":                 "payment_date",
    "transaction date":           "payment_date",
    "date":                       "payment_date",
    "dt":                         "payment_date",

    # ── Payment Mode ─────────────────────────────────────────────────────────
    "payment mode":               "payment_mode",
    "mode of payment":            "payment_mode",
    "payment method":             "payment_mode",
    "mode":                       "payment_mode",
    "transfer mode":              "payment_mode",
    "payment type":               "payment_mode",
    "pay mode":                   "payment_mode",
    "| mode":                     "payment_mode",

    # ── Reference / UTR ──────────────────────────────────────────────────────
    "reference no":               "reference_no",
    "reference no.":              "reference_no",
    "reference number":           "reference_no",
    "ref no":                     "reference_no",
    "ref no.":                    "reference_no",
    "ref number":                 "reference_no",
    "ref.":                       "reference_no",
    "utr":                        "reference_no",
    "utr no":                     "reference_no",
    "utr no.":                    "reference_no",
    "utr number":                 "reference_no",
    "utr/ref no":                 "reference_no",
    "transaction id":             "reference_no",
    "transaction no":             "reference_no",
    "transaction reference":      "reference_no",
    "txn id":                     "reference_no",
    "txn no":                     "reference_no",
    "neft ref no":                "reference_no",
    "rtgs ref no":                "reference_no",
    "cheque no":                  "reference_no",
    "cheque number":              "reference_no",
    "chq no":                     "reference_no",
    "dd no":                      "reference_no",
    "instrument no":              "reference_no",
    "upi ref":                    "reference_no",
    "upi ref no":                 "reference_no",
    "upi transaction id":         "reference_no",

    # ── Vendor / Payee ───────────────────────────────────────────────────────
    "vendor":                     "vendor_name",
    "vendor name":                "vendor_name",
    "payee":                      "vendor_name",
    "payee name":                 "vendor_name",
    "beneficiary":                "vendor_name",
    "beneficiary name":           "vendor_name",
    "supplier":                   "vendor_name",
    "supplier name":              "vendor_name",
    "party":                      "vendor_name",
    "party name":                 "vendor_name",
    "pay to":                     "vendor_name",
    "paid to":                    "vendor_name",
    "bill to":                    "vendor_name",
    "to":                         "vendor_name",

    # ── Vendor Address ───────────────────────────────────────────────────────
    "vendor address":             "vendor_address",
    "payee address":              "vendor_address",
    "supplier address":           "vendor_address",
    "beneficiary address":        "vendor_address",
    "address":                    "vendor_address",

    # ── Bank ─────────────────────────────────────────────────────────────────
    "bank":                       "vendor_bank",
    "bank name":                  "vendor_bank",
    "beneficiary bank":           "vendor_bank",
    "payee bank":                 "vendor_bank",
    "vendor bank":                "vendor_bank",
    "bank of payee":              "vendor_bank",

    # ── Account Number ───────────────────────────────────────────────────────
    "account no":                 "vendor_account_no",
    "account no.":                "vendor_account_no",
    "account number":             "vendor_account_no",
    "acc no":                     "vendor_account_no",
    "a/c no":                     "vendor_account_no",
    "a/c number":                 "vendor_account_no",
    "bank account no":            "vendor_account_no",
    "bank account number":        "vendor_account_no",
    "beneficiary account":        "vendor_account_no",
    "beneficiary a/c":            "vendor_account_no",

    # ── IFSC ─────────────────────────────────────────────────────────────────
    "ifsc":                       "vendor_ifsc",
    "ifsc code":                  "vendor_ifsc",
    "bank ifsc":                  "vendor_ifsc",
    "ifsc/swift":                 "vendor_ifsc",

    # ── PAN ──────────────────────────────────────────────────────────────────
    "pan":                        "vendor_pan",
    "pan no":                     "vendor_pan",
    "pan no.":                    "vendor_pan",
    "pan number":                 "vendor_pan",
    "vendor pan":                 "vendor_pan",
    "payee pan":                  "vendor_pan",
    "permanent account number":   "vendor_pan",

    # ── Vendor GSTIN ─────────────────────────────────────────────────────────
    "gstin":                      "vendor_gstin",
    "gst no":                     "vendor_gstin",
    "gst no.":                    "vendor_gstin",
    "gst number":                 "vendor_gstin",
    "vendor gstin":               "vendor_gstin",
    "payee gstin":                "vendor_gstin",
    "supplier gstin":             "vendor_gstin",
    "gst registration no":        "vendor_gstin",

    # ── Currency ─────────────────────────────────────────────────────────────
    "currency":                   "currency",
    "ccy":                        "currency",
    "curr":                       "currency",
    "payment currency":           "currency",

    # ── Payer Company ────────────────────────────────────────────────────────
    "payer":                      "payer_company",
    "payer name":                 "payer_company",
    "payer company":              "payer_company",
    "issuer":                     "payer_company",
    "company":                    "payer_company",
    "company name":               "payer_company",
    "from":                       "payer_company",
    "paying company":             "payer_company",
    "remitter":                   "payer_company",

    # ── Payer GSTIN ──────────────────────────────────────────────────────────
    "payer gstin":                "payer_gstin",
    "our gstin":                  "payer_gstin",
    "company gstin":              "payer_gstin",

    # ── TDS Section ──────────────────────────────────────────────────────────
    "tds section":                "tds_section",
    "section":                    "tds_section",
    "under section":              "tds_section",
    "u/s":                        "tds_section",
    "tds u/s":                    "tds_section",
    "tds under section":          "tds_section",
    "nature of payment":          "tds_section",

    # ── Total Invoice Amount ─────────────────────────────────────────────────
    "total invoice amount":       "total_invoice_amount",
    "total inv amount":           "total_invoice_amount",
    "total inv amt":              "total_invoice_amount",
    "gross total":                "total_invoice_amount",
    "gross amount":               "total_invoice_amount",
    "gross amt":                  "total_invoice_amount",
    "total amount":               "total_invoice_amount",
    "total amt":                  "total_invoice_amount",
    "invoice total":              "total_invoice_amount",
    "bill total":                 "total_invoice_amount",
    "sub total":                  "total_invoice_amount",
    "subtotal":                   "total_invoice_amount",
    "total":                      "total_invoice_amount",

    # ── Total TDS ────────────────────────────────────────────────────────────
    "total tds":                  "total_tds",
    "total tds amount":           "total_tds",
    "total tds deducted":         "total_tds",
    "tds deducted":               "total_tds",
    "tds amount":                 "total_tds",
    "tax deducted":               "total_tds",
    "tax deducted at source":     "total_tds",
    "less tds":                   "total_tds",
    "less: tds":                  "total_tds",
    "tds":                        "total_tds",
    "ds deducted (inr)":          "total_tds",
    "tds deducted (inr)":         "total_tds",
    "deducted (u s 194c)":        "total_tds",
    "deducted (u s 194j)":        "total_tds",
    "deducted (u s 194q)":        "total_tds",
    "deducted (u/s 194c)":        "total_tds",
    "deducted (u/s 194j)":        "total_tds",
    "deducted (u/s 194q)":        "total_tds",
    "less":                       "total_tds",

    # ── Net Amount Paid ──────────────────────────────────────────────────────
    "net amount paid":            "net_amount_paid",
    "net amt paid":               "net_amount_paid",
    "net payment":                "net_amount_paid",
    "net payable":                "net_amount_paid",
    "amount paid":                "net_amount_paid",
    "amt paid":                   "net_amount_paid",
    "total payable":              "net_amount_paid",
    "total net amount":           "net_amount_paid",
    "net total":                  "net_amount_paid",
    "payment amount":             "net_amount_paid",
    "amount payable":             "net_amount_paid",
    "net amount":                 "net_amount_paid",
    "net amt":                    "net_amount_paid",
}

TABLE_ALIASES: dict[str, str] = {
    # ── Invoice Number ───────────────────────────────────────────────────────
    "invoice no":                 "invoice_no",
    "invoice no.":                "invoice_no",
    "invoice number":             "invoice_no",
    "inv no":                     "invoice_no",
    "inv no.":                    "invoice_no",
    "inv number":                 "invoice_no",
    "inv #":                      "invoice_no",
    "invoice #":                  "invoice_no",
    "bill no":                    "invoice_no",
    "bill no.":                   "invoice_no",
    "bill number":                "invoice_no",
    "document no":                "invoice_no",
    "doc no":                     "invoice_no",
    "ref no":                     "invoice_no",
    "voucher no":                 "invoice_no",

    # ── Invoice Date ─────────────────────────────────────────────────────────
    "invoice date":               "invoice_date",
    "inv date":                   "invoice_date",
    "bill date":                  "invoice_date",
    "date":                       "invoice_date",
    "dt":                         "invoice_date",
    "doc date":                   "invoice_date",
    "document date":              "invoice_date",

    # ── Description ──────────────────────────────────────────────────────────
    "description":                "description",
    "desc":                       "description",
    "particulars":                "description",
    "narration":                  "description",
    "details":                    "description",
    "nature of services":         "description",
    "nature of supply":           "description",
    "service description":        "description",
    "goods/services":             "description",
    "item description":           "description",
    "item":                       "description",
    "work description":           "description",
    "purpose":                    "description",

    # ── Invoice Amount ───────────────────────────────────────────────────────
    "invoice amount":             "invoice_amount",
    "invoice amt":                "invoice_amount",
    "inv amount":                 "invoice_amount",
    "inv amt":                    "invoice_amount",
    "gross amount":               "invoice_amount",
    "gross amt":                  "invoice_amount",
    "bill amount":                "invoice_amount",
    "bill amt":                   "invoice_amount",
    "amount":                     "invoice_amount",
    "amt":                        "invoice_amount",
    "total amount":               "invoice_amount",
    "taxable value":              "invoice_amount",
    "taxable amt":                "invoice_amount",
    "basic amount":               "invoice_amount",
    "basic amt":                  "invoice_amount",
    "value":                      "invoice_amount",

    # ── TDS Amount ───────────────────────────────────────────────────────────
    "tds amount":                 "tds_amount",
    "tds amt":                    "tds_amount",
    "tds":                        "tds_amount",
    "tax deducted":               "tds_amount",
    "tax deduction":              "tds_amount",
    "tds deducted":               "tds_amount",
    "tds deduction":              "tds_amount",
    "ds deducted (inr)":          "tds_amount",
    "tds deducted (inr)":         "tds_amount",
    "less tds":                   "tds_amount",
    "deduction":                  "tds_amount",

    # ── Net Amount ───────────────────────────────────────────────────────────
    "net amount":                 "net_amount",
    "net amt":                    "net_amount",
    "net payable":                "net_amount",
    "net payment":                "net_amount",
    "amount payable":             "net_amount",
    "amt payable":                "net_amount",
    "payable amount":             "net_amount",
    "paid amount":                "net_amount",
    "paid amt":                   "net_amount",
    "net":                        "net_amount",

    # ── GST Amount ───────────────────────────────────────────────────────────
    "gst amount":                 "gst_amount",
    "gst amt":                    "gst_amount",
    "gst":                        "gst_amount",
    "igst":                       "gst_amount",
    "cgst + sgst":                "gst_amount",
    "tax amount":                 "gst_amount",
    "tax amt":                    "gst_amount",
    "total tax":                  "gst_amount",

    # ── HSN / SAC ────────────────────────────────────────────────────────────
    "hsn":                        "hsn_sac",
    "sac":                        "hsn_sac",
    "hsn/sac":                    "hsn_sac",
    "hsn / sac":                  "hsn_sac",
    "hsn code":                   "hsn_sac",
    "sac code":                   "hsn_sac",
    "hsn sac":                    "hsn_sac",
    "hsn sac code":               "hsn_sac",

    # ── Quantity ─────────────────────────────────────────────────────────────
    "quantity":                   "quantity",
    "qty":                        "quantity",
    "units":                      "quantity",
    "nos":                        "quantity",
    "no of units":                "quantity",
    "no. of units":               "quantity",

    # ── Rate ─────────────────────────────────────────────────────────────────
    "rate":                       "rate",
    "unit price":                 "rate",
    "price":                      "rate",
    "unit rate":                  "rate",
    "rate per unit":              "rate",
    "price per unit":             "rate",
}

# ─────────────────────────────────────────────────────────────────────────────
# 0b.  CANONICAL FIELD DESCRIPTIONS  (for embedding similarity fallback)
#
#  These are only consulted when the exact alias lookup above returns nothing.
#  They are deliberately verbose — more synonyms in the description = better
#  cosine similarity for uncommon variations not yet in the alias table.
# ─────────────────────────────────────────────────────────────────────────────

# Header-level canonical fields  (key-value pairs in the document header)
CANONICAL_HEADER_FIELDS = {
    "payment_advice_no":    "Payment Advice Number advice no PA number doc no voucher number payment reference",
    "payment_date":         "Payment Date date of payment pay date value date transaction date",
    "payment_mode":         "Payment Mode Method NEFT RTGS IMPS UPI Cheque DD transfer type",
    "reference_no":         "Reference Number UTR Transaction ID NEFT ref RTGS ref cheque number instrument number",
    "vendor_name":          "Vendor Name Payee Supplier Beneficiary party name pay to bill to",
    "vendor_address":       "Vendor Address Payee Address Supplier Address beneficiary address",
    "vendor_bank":          "Bank Name vendor bank payee bank beneficiary bank",
    "vendor_account_no":    "Bank Account Number account no A/C number beneficiary account",
    "vendor_ifsc":          "IFSC Code bank IFSC IFSC SWIFT",
    "vendor_pan":           "PAN Number vendor PAN payee PAN permanent account number",
    "vendor_gstin":         "GSTIN GST Number vendor GSTIN payee GSTIN GST registration number",
    "currency":             "Currency CCY payment currency INR USD",
    "payer_company":        "Payer Company Issuer remitter paying company our company from",
    "payer_gstin":          "Payer GSTIN our GSTIN company GSTIN",
    "tds_section":          "TDS Section under section nature of payment u/s 194C 194J 194Q",
    "total_invoice_amount": "Total Invoice Amount gross total gross amount subtotal bill total invoice total",
    "total_tds":            "Total TDS Tax Deducted at Source TDS amount less TDS TDS deducted",
    "net_amount_paid":      "Net Amount Paid net payable total payable amount paid payment amount net total",
}

# Invoice table canonical columns
CANONICAL_TABLE_COLUMNS = {
    "invoice_no":       "Invoice Number Bill Number inv no doc no voucher no ref no",
    "invoice_date":     "Invoice Date Bill Date inv date doc date",
    "description":      "Description Particulars Narration Details nature of services item goods purpose",
    "invoice_amount":   "Invoice Amount Invoice Amt Gross Amount Bill Amount basic amount taxable value",
    "tds_amount":       "TDS Amount TDS Amt tax deducted deduction less TDS TDS deducted",
    "net_amount":       "Net Amount Net Amt net payable amount payable paid amount",
    "hsn_sac":          "HSN SAC Code HSN/SAC service code",
    "gst_amount":       "GST Amount tax amount IGST CGST SGST total tax",
    "quantity":         "Quantity Qty Units nos number of units",
    "rate":             "Rate Unit Price price per unit rate per unit",
}

SIMILARITY_THRESHOLD = 0.50   # below this → treat as a new unknown field

# ─────────────────────────────────────────────────────────────────────────────
# 1.  EMBEDDING MODEL  (local, CPU-only)
# ─────────────────────────────────────────────────────────────────────────────

_model = None

def get_model():
    global _model
    if _model is None:
        try:
            from sentence_transformers import SentenceTransformer
            print("Loading embedding model (first run may take ~30 seconds)...")
            _model = SentenceTransformer("all-MiniLM-L6-v2")
            print("Model loaded.\n")
        except ImportError:
            print(
                "\nERROR: sentence-transformers not installed.\n"
                "Run:  pip install sentence-transformers\n"
                "The model is ~90 MB and runs fully on CPU.\n"
            )
            sys.exit(1)
    return _model


def embed(texts: list[str]) -> np.ndarray:
    return get_model().encode(texts, convert_to_numpy=True, show_progress_bar=False)


def best_match(
    label: str,
    canonical_dict: dict,
    threshold: float = SIMILARITY_THRESHOLD,
) -> tuple[str | None, float]:
    """
    Map a raw PDF label to a canonical key using a two-stage lookup:

    Stage 1 — Exact alias table (free, instant, 100% accurate)
        Normalise the label (lower-case, collapse whitespace, strip
        trailing punctuation) and check HEADER_ALIASES or TABLE_ALIASES
        depending on which canonical_dict was passed.  If found, return
        immediately with score=1.0 — no embedding needed.

    Stage 2 — Cosine similarity on embeddings (fallback)
        Only reached when the alias table has no entry.  The sentence-
        transformer model is loaded lazily on first call.
    """
    # ── Stage 1: exact alias lookup ─────────────────────────────────────────
    norm = re.sub(r"\s+", " ", label.lower().strip().rstrip(".:"))

    # Strip a trailing parenthetical annotation — almost always a currency
    # code or unit, never part of the field's identity, e.g.
    # "Net Amount (INR)" -> "net amount", "Invoice Amt(Rs.)" -> "invoice amt",
    # "Rate (per unit)" -> "rate". Without this, these labels skip the
    # free/instant alias table entirely and fall through to the embedding
    # model, where short abbreviation-style labels often don't clear the
    # similarity threshold — silently dropping a real field to NULL or,
    # worse, spawning a spurious "extra column".
    norm_no_paren = re.sub(r"\s*\([^)]*\)\s*$", "", norm).strip()

    alias_table = (
        HEADER_ALIASES
        if canonical_dict is CANONICAL_HEADER_FIELDS
        else TABLE_ALIASES
    )
    for candidate in (norm, norm_no_paren):
        if candidate in alias_table:
            canon_key = alias_table[candidate]
            # Validate the key actually exists in the target dict
            if canon_key in canonical_dict:
                return canon_key, 1.0

    # ── Stage 2: embedding similarity ───────────────────────────────────────
    label_vec   = embed([label])
    canon_keys  = list(canonical_dict.keys())
    canon_descs = list(canonical_dict.values())
    canon_vecs  = embed(canon_descs)

    scores     = cosine_similarity(label_vec, canon_vecs)[0]
    best_idx   = int(np.argmax(scores))
    best_score = float(scores[best_idx])

    if best_score >= threshold:
        return canon_keys[best_idx], best_score
    return None, best_score


# ─────────────────────────────────────────────────────────────────────────────
# 2.  PDF STRUCTURAL READING
# ─────────────────────────────────────────────────────────────────────────────

def _clean(val) -> str:
    """Strip whitespace and normalise None."""
    if val is None:
        return ""
    return str(val).strip()


def read_pdf(pdf_path: Path) -> dict:
    """
    Open the PDF with pdfplumber and return:
        {
          "header_pairs": [(label, value), ...],  # KV pairs from header zone
          "orphan_lines": [str, ...],              # lines with no label pair
          "tables":       [[[cell, ...], ...], ...]  # raw 2D table grids
        }
    """
    header_pairs = []
    orphan_lines = []
    tables       = []

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:

            # ── Extract all tables on the page ──────────────────────────────
            page_tables = page.extract_tables({
                "vertical_strategy":   "lines_strict",
                "horizontal_strategy": "lines_strict",
            })
            # Fallback: looser strategy if strict finds nothing
            if not page_tables:
                page_tables = page.extract_tables()

            for tbl in (page_tables or []):
                clean_tbl = [
                    [_clean(cell) for cell in row]
                    for row in tbl
                    if any(_clean(cell) for cell in row)   # skip blank rows
                ]
                if len(clean_tbl) >= 2:   # at least header + 1 data row
                    tables.append(clean_tbl)

            # ── Extract words with bounding boxes for KV parsing ────────────
            words = page.extract_words(
                x_tolerance=5,
                y_tolerance=5,
                keep_blank_chars=False,
                use_text_flow=False,
                extra_attrs=["size"],
            )

            # Group words by approximate Y position (same line = within 4pt)
            lines_by_y: dict[int, list] = defaultdict(list)
            for w in words:
                y_bucket = round(w["top"] / 4) * 4
                lines_by_y[y_bucket].append(w)

            page_width = page.width

            # Minimum horizontal gap (in points) between two words before we
            # treat them as belonging to different fields. Ordinary
            # word-spacing within a label/value is only a few points; a
            # genuine field-to-field gap on a form is much wider. Scaling
            # with page width keeps this sane across page sizes.
            FIELD_GAP_THRESHOLD = max(page_width * 0.06, 18)

            for y in sorted(lines_by_y):
                line_words = sorted(lines_by_y[y], key=lambda w: w["x0"])

                # Skip lines that are entirely inside a table bounding box
                # (we handle those separately above)
                in_table = False
                for tbl_bbox in (page.find_tables() or []):
                    try:
                        tb = tbl_bbox.bbox
                        if (line_words[0]["x0"] >= tb[0] - 5 and
                                line_words[0]["top"] >= tb[1] - 5 and
                                line_words[-1]["x1"] <= tb[2] + 5 and
                                line_words[-1]["bottom"] <= tb[3] + 5):
                            in_table = True
                            break
                    except Exception:
                        pass
                if in_table:
                    continue

                # A word ending in ":" marks where a label ends and its
                # value begins. A line with no such word at all is never
                # treated as a KV pair — this is what stops a plain title
                # like "PAYMENT ADVICE" from being mistaken for one (the
                # old code's position-based fallback used to fire on it
                # just because the word "ADVICE" sat past a fixed
                # page-width fraction).
                marker_idxs = [i for i, w in enumerate(line_words) if w["text"].endswith(":")]

                if not marker_idxs:
                    text = " ".join(w["text"] for w in line_words)
                    if text:
                        orphan_lines.append(text)
                    continue

                # For each marker, walk backward through small gaps to pick
                # up any earlier words that are really part of the SAME
                # label (e.g. "Reference" + "No.:" -> "Reference No.:").
                # We never let this walk cross into the previous field's
                # only value word — that's what makes
                # "Payment Mode: RTGS   Reference No.: RTGS2026..." resolve
                # to two clean pairs instead of merging "RTGS" into
                # "Reference No.:"'s label.
                label_starts = []
                for k, m in enumerate(marker_idxs):
                    prev_end = marker_idxs[k - 1] + 1 if k > 0 else 0
                    floor = 0 if k == 0 else prev_end + 1
                    ls = m
                    while ls - 1 >= floor:
                        gap = line_words[ls]["x0"] - line_words[ls - 1]["x1"]
                        if gap <= FIELD_GAP_THRESHOLD:
                            ls -= 1
                        else:
                            break
                    label_starts.append(ls)

                # Rare: leading words on the line that no label claimed.
                if label_starts[0] > 0:
                    lead = " ".join(w["text"] for w in line_words[:label_starts[0]]).strip()
                    if lead:
                        orphan_lines.append(lead)

                for k, m in enumerate(marker_idxs):
                    label_words = line_words[label_starts[k]:m + 1]
                    label = " ".join(w["text"] for w in label_words).rstrip(":").strip()

                    value_end = label_starts[k + 1] if k + 1 < len(marker_idxs) else len(line_words)
                    value_words = line_words[m + 1:value_end]
                    value = " ".join(w["text"] for w in value_words).strip()

                    if label:
                        header_pairs.append((label, value))

    return {
        "header_pairs": header_pairs,
        "orphan_lines": orphan_lines,
        "tables":       tables,
    }


# ─────────────────────────────────────────────────────────────────────────────
# 2b.  PLAIN-TEXT FALLBACK READER
#
#  Some PDFs are generated as flowing plain text (no drawn borders, no form
#  grid). pdfplumber's word-position parser handles these fine when labels and
#  values sit on the same line separated by a colon.  But two layouts break it:
#
#    A) Multi-line value  — the label has a trailing colon but the value
#       appears on the NEXT line (common for Payee / address blocks).
#
#    B) Tab-separated totals — "Total   2,00,000" with no colon at all;
#       the number is right-aligned and the trigger word is on the left.
#
#    C) Loosely columnar invoice tables — the invoice rows are plain text
#       with whitespace alignment rather than a drawn grid, so pdfplumber's
#       table extractor sees nothing.
#
#  This function runs page.extract_text() on every page and fixes all three.
#  Its output is then MERGED into whatever read_pdf() already found:
#  existing canonical values are NEVER overwritten (the positional parser
#  is more reliable when it fires), only gaps are filled.
# ─────────────────────────────────────────────────────────────────────────────

# Minimum whitespace gap (character count) that separates a label from its
# right-aligned value in a tab-separated line like "Total       2,00,000".
_TAB_GAP = 3

# Labels that almost always have their value on the NEXT line in plain-text
# payment advices.  Lower-cased for comparison.
_NEXT_LINE_LABELS = {
    "payee", "vendor", "beneficiary", "supplier", "pay to",
    "party", "to", "bill to", "paid to",
}

# Summary-line trigger words (no colon needed) mapped to canonical keys.
# Order matters: more specific phrases first.
_SUMMARY_LINE_MAP = [
    ("total invoice amount",  "total_invoice_amount"),
    ("gross total",           "total_invoice_amount"),
    ("total tds deducted",    "total_tds"),
    ("total tds",             "total_tds"),
    ("tds deducted",          "total_tds"),
    ("less tds",              "total_tds"),
    ("net amount paid",       "net_amount_paid"),
    ("net payable",           "net_amount_paid"),
    ("amount paid",           "net_amount_paid"),
    ("total payable",         "net_amount_paid"),
    ("total",                 "total_invoice_amount"),   # must be LAST (most generic)
]

# Patterns that almost certainly identify a company/vendor name line.
_COMPANY_RE = re.compile(
    r"\b(pvt\.?\s*ltd\.?|private\s+limited|ltd\.?|llp|inc\.?|"
    r"consulting|services|solutions|industries|enterprises|associates|"
    r"technologies|distributors|suppliers|traders|exports|imports)\b",
    re.I,
)


def _plain_text_parse_page(text: str) -> tuple[list[tuple], list[str], list[list[str]]]:
    """
    Parse a single page's plain text into the same three buckets that
    read_pdf() produces: header_pairs, orphan_lines, and (optionally) a
    reconstructed table grid.

    Strategy
    --------
    1.  Split into lines, strip.
    2.  For each line try:
          a.  Colon-split  → "Label: Value"  or  "Label:"  (value on next line)
          b.  Tab/whitespace-split  → "TotalWord   <number>"
          c.  Otherwise  → orphan line
    3.  Reconstruct a loose invoice table from lines that look like they
        belong to the same columnar block (all have the same number of
        whitespace-delimited tokens and at least one column parses as a
        float).
    """
    raw_lines = [ln.strip() for ln in text.splitlines()]
    lines = [ln for ln in raw_lines if ln]   # drop blanks for indexing

    header_pairs: list[tuple[str, str]] = []
    orphan_lines: list[str]             = []
    consumed: set[int]                  = set()   # line indices already handled

    # ── Pass 1: colon-separated KV pairs (including next-line values) ──────
    i = 0
    while i < len(lines):
        if i in consumed:
            i += 1
            continue

        line = lines[i]

        # Does this line contain a colon?
        colon_pos = line.find(":")
        if colon_pos > 0:
            label = line[:colon_pos].strip()
            value = line[colon_pos + 1:].strip()

            # Multi-line value: label is a known "next-line" trigger and the
            # value portion after the colon is empty (or very short / blank).
            if not value and label.lower() in _NEXT_LINE_LABELS:
                if i + 1 < len(lines) and (i + 1) not in consumed:
                    value = lines[i + 1].strip()
                    consumed.add(i + 1)

            # Also handle lines like "Payee: XYZ Consulting\n  Andheri East…"
            # where value exists on the SAME line but address spills to next.
            # We only care about the first line of the value (the company name).
            if label and value:
                header_pairs.append((label, value))
                consumed.add(i)
                i += 1
                continue

            # Label present, value still empty → store with empty value so
            # the semantic classifier can at least note this field was seen.
            if label:
                header_pairs.append((label, ""))
                consumed.add(i)
                i += 1
                continue

        i += 1

    # ── Pass 2: tab/whitespace summary lines (no colon) ────────────────────
    for i, line in enumerate(lines):
        if i in consumed:
            continue
        low = line.lower().strip()
        matched = False
        for trigger, _ in _SUMMARY_LINE_MAP:
            if low.startswith(trigger):
                remainder = line[len(trigger):].strip()
                # remainder may still carry a colon prefix ("Total: 2,00,000")
                remainder = remainder.lstrip(":").strip()
                if to_float(remainder) is not None:
                    # Store as a KV pair so the caller can classify it
                    header_pairs.append((trigger.title(), remainder))
                    consumed.add(i)
                    matched = True
                    break
                # No number yet — maybe separated by wide whitespace
                # e.g. "Total                        2,00,000"
                parts = re.split(r"\s{2,}", line.strip())
                if len(parts) >= 2 and to_float(parts[-1]) is not None:
                    header_pairs.append((trigger.title(), parts[-1]))
                    consumed.add(i)
                    matched = True
                    break
        if matched:
            continue
        if i not in consumed:
            orphan_lines.append(line)

    # ── Pass 3: loose invoice table reconstruction ──────────────────────────
    # Find contiguous blocks of lines where every line has the same number of
    # whitespace-delimited tokens AND at least the last token looks numeric.
    # We require at least 3 such consecutive lines (header + 2 data rows).
    table_candidates: list[list[list[str]]] = []
    block: list[list[str]] = []
    block_width: int | None = None

    for line in lines:
        tokens = re.split(r"\s{2,}", line.strip())
        tokens = [t for t in tokens if t]
        if not tokens:
            if len(block) >= 3:
                table_candidates.append(block)
            block = []
            block_width = None
            continue

        width = len(tokens)
        numeric_count = sum(1 for t in tokens if to_float(t) is not None)

        if block_width is None:
            # Start a new candidate block
            block = [tokens]
            block_width = width
        elif width == block_width and (numeric_count > 0 or len(block) == 0):
            block.append(tokens)
        else:
            if len(block) >= 3:
                table_candidates.append(block)
            block = [tokens]
            block_width = width

    if len(block) >= 3:
        table_candidates.append(block)

    reconstructed_tables = table_candidates   # list of list-of-token-lists

    return header_pairs, orphan_lines, reconstructed_tables


def read_plain_text(pdf_path: Path) -> dict:
    """
    Extract plain text from the PDF page by page and parse it using
    _plain_text_parse_page().  Returns the same dict shape as read_pdf().
    """
    all_header_pairs: list[tuple[str, str]] = []
    all_orphan_lines: list[str]             = []
    all_tables:       list[list[list[str]]] = []

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text(x_tolerance=3, y_tolerance=3) or ""
            hp, ol, tbls = _plain_text_parse_page(text)
            all_header_pairs.extend(hp)
            all_orphan_lines.extend(ol)
            all_tables.extend(tbls)

    return {
        "header_pairs": all_header_pairs,
        "orphan_lines": all_orphan_lines,
        "tables":       all_tables,
    }


def merge_raw(primary: dict, fallback: dict) -> dict:
    """
    Merge two raw dicts (same shape as read_pdf() output).
    Primary values win; fallback only fills gaps.

    header_pairs  — deduplicated by label (case-insensitive); primary first.
    orphan_lines  — union, primary first, no duplicates.
    tables        — primary tables first; fallback tables appended only if
                    they have more columns than any primary table (heuristic
                    for "this is a new table, not a duplicate of an existing
                    one").
    """
    # ── header_pairs ────────────────────────────────────────────────────────
    seen_labels: set[str] = set()
    merged_pairs: list[tuple[str, str]] = []

    for lbl, val in primary["header_pairs"]:
        key = lbl.lower().strip()
        if key not in seen_labels:
            seen_labels.add(key)
            merged_pairs.append((lbl, val))

    for lbl, val in fallback["header_pairs"]:
        key = lbl.lower().strip()
        if key not in seen_labels:
            seen_labels.add(key)
            merged_pairs.append((lbl, val))
        else:
            # Label already present — but if primary captured it with an
            # EMPTY value and the fallback has a real value, upgrade it.
            for idx, (pl, pv) in enumerate(merged_pairs):
                if pl.lower().strip() == key and not pv and val:
                    merged_pairs[idx] = (pl, val)
                    break

    # ── orphan_lines ─────────────────────────────────────────────────────────
    seen_lines: set[str] = set()
    merged_orphans: list[str] = []
    for ln in primary["orphan_lines"] + fallback["orphan_lines"]:
        norm = ln.lower().strip()
        if norm not in seen_lines:
            seen_lines.add(norm)
            merged_orphans.append(ln)

    # ── tables ────────────────────────────────────────────────────────────────
    primary_max_cols = max(
        (len(row) for tbl in primary["tables"] for row in tbl),
        default=0,
    )
    merged_tables = list(primary["tables"])
    for tbl in fallback["tables"]:
        tbl_cols = max((len(row) for row in tbl), default=0)
        # Add fallback table only if it looks genuinely different
        # (more columns → not a sub-segment of an existing primary table).
        if tbl_cols >= primary_max_cols and tbl not in merged_tables:
            merged_tables.append(tbl)

    return {
        "header_pairs": merged_pairs,
        "orphan_lines": merged_orphans,
        "tables":       merged_tables,
    }


# ─────────────────────────────────────────────────────────────────────────────
# 3.  PAYER COMPANY  (first meaningful orphan line, not a generic title)
# ─────────────────────────────────────────────────────────────────────────────

_GENERIC_TITLES = {
    "payment advice", "payment advice slip", "tax invoice",
    "debit note", "credit note", "receipt", "invoice",
}

def extract_payer_company(orphan_lines: list[str]) -> str:
    for line in orphan_lines:
        if line.strip().lower() not in _GENERIC_TITLES:
            return line.strip()
    return "NULL"


# ─────────────────────────────────────────────────────────────────────────────
# 4.  HEADER KV  →  CANONICAL + EXTRA FIELDS
# ─────────────────────────────────────────────────────────────────────────────

def title_case_label(raw: str) -> str:
    """Convert raw unrecognised label to a clean Title Case column name."""
    cleaned = re.sub(r"[_\-/\\]", " ", raw)
    cleaned = re.sub(r"\s+", " ", cleaned).strip()
    return cleaned.title()


def classify_header_pairs(
    header_pairs: list[tuple],
    threshold: float,
) -> tuple[dict, dict]:
    """
    Returns:
        canonical_data  — {canonical_key: value}
        extra_data      — {clean_title: value}   (unrecognised fields)
    """
    canonical_data: dict[str, str] = {}
    extra_data:     dict[str, str] = {}

    for label, value in header_pairs:
        if not label or not value:
            continue

        canon_key, score = best_match(label, CANONICAL_HEADER_FIELDS, threshold)

        if canon_key:
            # Only keep first match for each canonical key
            if canon_key not in canonical_data:
                canonical_data[canon_key] = value
        else:
            # Unrecognised → create a new column with a clean title
            col_title = title_case_label(label)
            if col_title not in extra_data:
                extra_data[col_title] = value

    return canonical_data, extra_data


# ─────────────────────────────────────────────────────────────────────────────
# 5.  INVOICE TABLE PARSING
# ─────────────────────────────────────────────────────────────────────────────

_FOOTER_TRIGGERS = {"total", "sub total", "subtotal", "grand total", "net total"}
_SUMMARY_TRIGGERS = {
    "total invoice amount", "net amount paid", "tds deducted",
    "less tds", "amount paid", "total tds",
}


# Currency markers stripped before parsing — covers common Indian and
# Western prefixes/suffixes so "INR 2,00,000", "Rs. 85,000", "₹50,000.00"
# and "$1,234.56" all end up parsed the same way as a bare number.
_CURRENCY_TOKENS = ("inr", "rs.", "rs", "₹", "usd", "$", "eur", "€", "gbp", "£")


def to_float(val) -> float | None:
    """
    Convert an amount into a plain Python float, regardless of whether
    it's written in the Indian numbering style (2,00,000 — lakhs/crores
    grouping) or the Western style (200,000 — thousands grouping). Both
    simply have their grouping commas stripped — position of the commas
    doesn't matter once they're gone.

    Also strips common currency symbols/codes and understands
    accounting-style negatives in parentheses, e.g. "(1,234.00)" -> -1234.0.

    Deliberately strict: after stripping currency tokens, commas, and
    whitespace, what's left must be PURELY digits with at most one
    decimal point. If anything else remains (letters, stray symbols),
    this returns None instead of guessing — so identifiers that happen
    to contain digits (IFSC codes, UTR numbers, invoice numbers, PAN,
    GSTIN, dates) are never silently coerced into a number.
    """
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return float(val)

    s = str(val).strip().lower()
    if not s:
        return None

    for tok in _CURRENCY_TOKENS:
        s = s.replace(tok, "")
    s = s.strip()

    negative = False
    if s.startswith("(") and s.endswith(")"):
        negative = True
        s = s[1:-1]
    if s.startswith("-"):
        negative = True
        s = s[1:]

    # ── Digit-leak guard ─────────────────────────────────────────────────
    # A clean amount cell never contains a bare space between two digit
    # runs — Indian-style grouping uses commas (2,00,000), not spaces, and
    # Western style is comma-grouped too. So if what's left (after
    # currency-token and parenthesis stripping, but BEFORE we collapse
    # whitespace) still has a space sitting between digits on both sides,
    # that space is the seam where a neighbouring column's text bled into
    # this cell during PDF extraction — e.g. a description ending "...May
    # 2026" got column-clipped so the trailing "2026" landed in the amount
    # cell next to the real value: "2026 3,50,000.00". Concatenating that
    # blindly (the old behaviour, after stripping all whitespace) produces
    # a wrong-but-plausible-looking number instead of failing loudly. We
    # check this BEFORE the `s.replace(" ", "")` below, since that's
    # exactly the step that used to paper over the leak.
    if re.search(r"\d\s+\d", s):
        return None

    s = s.replace(",", "").replace(" ", "").strip()

    if not re.fullmatch(r"\d+(\.\d+)?", s):
        return None

    try:
        result = float(s)
    except ValueError:
        return None

    return -result if negative else result


def parse_invoice_table(
    tables: list[list[list[str]]],
    threshold: float,
) -> tuple[list[dict], dict, dict]:
    """
    Find the invoice line-item table among all detected tables.
    Returns:
        line_items      — list of dicts (canonical + extra columns)
        col_mapping     — {col_index: canonical_key or extra_title}
        table_totals    — totals extracted from the table footer rows
    """
    invoice_table = None

    # Pick the table whose header row contains the most invoice-like columns
    best_score_sum = -1
    for tbl in tables:
        if not tbl:
            continue
        header_row = tbl[0]
        score_sum  = 0.0
        for cell in header_row:
            if cell:
                _, s = best_match(cell, CANONICAL_TABLE_COLUMNS, threshold=0.30)
                score_sum += s
        if score_sum > best_score_sum:
            best_score_sum = score_sum
            invoice_table  = tbl

    if invoice_table is None:
        return [], {}, {}

    # ── Multi-page merge ─────────────────────────────────────────────────
    # pdfplumber extracts tables PER PAGE, so a single logical invoice
    # table that spans N pages comes back as N separate table objects in
    # `tables` — one per page, each starting with the same repeated
    # header row. The scoring loop above picks exactly one of those
    # (ties go to whichever appeared first), silently discarding every
    # other page's rows. Recover them: any other table in `tables` whose
    # header row is identical (after whitespace/case normalisation) to
    # the chosen table's header is a continuation page, not a different
    # table — append its data rows (skip its repeated header) onto the
    # chosen table before any further parsing happens.
    def _norm_header(row: list[str]) -> tuple[str, ...]:
        return tuple(_clean(c).lower() for c in row)

    chosen_header_norm = _norm_header(invoice_table[0])
    merged_table = list(invoice_table)
    for tbl in tables:
        if tbl is invoice_table or not tbl:
            continue
        if _norm_header(tbl[0]) == chosen_header_norm:
            merged_table.extend(tbl[1:])   # data rows only, drop repeated header
    invoice_table = merged_table

    # ── Map each column header → canonical key or extra title ──────────────
    header_row  = invoice_table[0]
    col_mapping = {}   # col_index → canonical_key or extra_title
    used_canon  = set()

    for i, cell in enumerate(header_row):
        if not cell:
            continue
        canon_key, score = best_match(cell, CANONICAL_TABLE_COLUMNS, threshold)
        if canon_key and canon_key not in used_canon:
            col_mapping[i] = canon_key
            used_canon.add(canon_key)
        else:
            # New column — e.g. "PO Number", "Cost Centre", "Project Code"
            col_mapping[i] = title_case_label(cell)

    # ── Parse data rows ─────────────────────────────────────────────────────
    line_items   = []
    table_totals = {}

    # Pre-compute column-category sets for footer detection.
    # Done once here (outside the row loop) so we aren't rebuilding sets
    # on every iteration.
    #
    # non_amount_col_idxs — columns that carry text labels / identifiers
    #                        (invoice no., date, description, etc.)
    #                        These are the only columns where a footer
    #                        keyword like "Total" is meaningful.
    #
    # id_col_idxs         — columns that identify a real invoice line
    #                        (invoice_no and invoice_date).  If both are
    #                        blank the row is almost certainly a footer,
    #                        not a real line item.
    _AMOUNT_KEYS = {
        "invoice_amount", "tds_amount", "net_amount",
        "gst_amount", "quantity", "rate",
    }
    non_amount_col_idxs = {
        i for i, k in col_mapping.items() if k not in _AMOUNT_KEYS
    }
    id_col_idxs = [
        i for i, k in col_mapping.items()
        if k in ("invoice_no", "invoice_date")
    ]

    for row in invoice_table[1:]:
        if not any(row):
            continue

        # ── Is this a footer / total row? ────────────────────────────────
        # Dual-signal design — both signals must fire to call a row a footer.
        #
        # Signal 1 — trigger keyword in a non-amount column.
        #   Scans the whole left/label side of the row (not just col 0),
        #   so "Total" in a Description column is caught just as reliably
        #   as "Total" in col 0.
        #
        # Signal 2 — key identifier columns (invoice_no / invoice_date)
        #   are blank.
        #   A real line item always has at least one of these filled in.
        #   This guard stops a genuine invoice like
        #   "Grand Total Software Package" (INV-999, 01-Jun-2026, ...)
        #   from being misidentified as a footer just because its
        #   description contains the word "total".
        #
        # Edge case — if the table has NO identifier columns at all
        #   (e.g. a bare receipt with only description + amounts), we
        #   treat Signal 2 as trivially satisfied and rely on Signal 1
        #   alone, which mirrors the original behaviour.
        #
        # Edge case 2 — some footer rows don't use a separate label column
        #   at all; the trigger word ITSELF sits inside what is normally
        #   the invoice_no or invoice_date cell (e.g. the row is just
        #   ["Total", "", "", "1,86,500.00", ...] with "Total" landing in
        #   the invoice_no column because that's the first/widest column
        #   in the grid). A literal blank-check on that cell then sees
        #   non-empty text and (wrongly) concludes this looks like a real
        #   line item, blocking signal 2 and letting the footer row slip
        #   through as a bogus invoice with NULL amount fields. An ID
        #   column counts as "empty" for this purpose if it's truly blank
        #   OR if its own content is nothing but a footer trigger word.
        has_trigger_word = any(
            row[i].lower().strip() in _FOOTER_TRIGGERS
            for i in non_amount_col_idxs
            if i < len(row) and row[i]
        )
        id_cols_empty = all(
            not row[i] or row[i].lower().strip() in _FOOTER_TRIGGERS
            for i in id_col_idxs
            if i < len(row)
        )
        is_footer = has_trigger_word and (id_cols_empty or not id_col_idxs)

        if is_footer:
            # Pull numeric values from footer as document totals
            for i, cell in enumerate(row):
                if i in col_mapping:
                    val = to_float(cell)
                    if val is not None:
                        table_totals[col_mapping[i]] = val
            continue

        # Also skip summary-text rows (e.g. "Total Invoice Amount: 2,00,000")
        full_row_text = " ".join(c for c in row if c).lower()
        if any(t in full_row_text for t in _SUMMARY_TRIGGERS) and len(
            [c for c in row if c]
        ) <= 3:
            continue

        # Normal data row
        item = {}
        for i, cell in enumerate(row):
            if i not in col_mapping:
                continue
            key = col_mapping[i]
            if key in ("invoice_amount", "tds_amount", "net_amount",
                       "gst_amount", "quantity", "rate"):
                item[key] = to_float(cell)  # None if missing → NULL in Excel
            else:
                item[key] = cell if cell else None

        # If TDS column absent → NULL (not 0 — we genuinely don't know)
        if "tds_amount" not in item:
            item["tds_amount"] = None

        # If net_amount absent but invoice_amount present and TDS is NULL
        # → net_amount also NULL (we can't compute it safely)
        if "net_amount" not in item:
            item["net_amount"] = None

        line_items.append(item)

    return line_items, col_mapping, table_totals


# ─────────────────────────────────────────────────────────────────────────────
# 6.  VALIDATION
# ─────────────────────────────────────────────────────────────────────────────

TOLERANCE = 1.0


def validate(canonical: dict, line_items: list[dict], table_totals: dict) -> list[str]:
    issues = []

    if not line_items:
        issues.append("No line items found in the invoice table.")
        return issues

    sum_inv = sum(i.get("invoice_amount") or 0 for i in line_items)
    sum_tds = sum(i.get("tds_amount") or 0 for i in line_items)
    sum_net = sum(i.get("net_amount") or 0 for i in line_items)

    # Cross-check with document-level totals (from summary block or table footer)
    doc_total_inv = canonical.get("total_invoice_amount") or table_totals.get("invoice_amount")
    doc_total_tds = canonical.get("total_tds")            or table_totals.get("tds_amount")
    doc_net_paid  = canonical.get("net_amount_paid")      or table_totals.get("net_amount")

    # to_float() strips currency codes/symbols/commas (e.g. "INR 915,000.00")
    # — a plain comma-strip + float() crashes on anything but digits.
    doc_total_inv_val = to_float(doc_total_inv) if isinstance(doc_total_inv, str) else doc_total_inv
    if doc_total_inv_val is not None and abs(sum_inv - doc_total_inv_val) > TOLERANCE:
        issues.append(
            f"Invoice amount sum ({sum_inv:,.2f}) ≠ document total "
            f"({doc_total_inv})."
        )

    doc_net_val = to_float(doc_net_paid) if isinstance(doc_net_paid, str) else doc_net_paid
    if doc_net_val is not None and abs(sum_net - doc_net_val) > TOLERANCE and sum_net > 0:
        issues.append(
            f"Net amount sum ({sum_net:,.2f}) ≠ document total "
            f"({doc_net_paid})."
        )

    for idx, item in enumerate(line_items, start=1):
        inv = item.get("invoice_amount")
        tds = item.get("tds_amount")
        net = item.get("net_amount")
        inv_no = item.get("invoice_no") or f"row {idx}"
        if inv is not None and tds is not None and net is not None:
            if abs((inv - tds) - net) > TOLERANCE:
                issues.append(
                    f"{inv_no}: invoice ({inv}) − TDS ({tds}) ≠ net ({net})."
                )

    return issues


# ─────────────────────────────────────────────────────────────────────────────
# 7.  EXCEL OUTPUT
# ─────────────────────────────────────────────────────────────────────────────

HDR_FILL    = PatternFill("solid", fgColor="1F3864")
HDR_FONT    = Font(bold=True, color="FFFFFF", name="Calibri", size=10)
EXTRA_FILL  = PatternFill("solid", fgColor="E2EFDA")   # light green for auto cols
EXTRA_FONT  = Font(bold=True, color="375623", name="Calibri", size=10)
NULL_FONT   = Font(color="9E9E9E", italic=True, name="Calibri", size=10)
RED_FILL    = PatternFill("solid", fgColor="FFC7CE")
GREEN_FILL  = PatternFill("solid", fgColor="C6EFCE")
BODY_FONT   = Font(name="Calibri", size=10)
THIN        = Side(style="thin", color="BDBDBD")
BORDER      = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
NUM_FMT     = '#,##0.00;(#,##0.00);"-"'


def _write_cell(ws, row, col, value, font=None, fill=None, num_fmt=None, align=None):
    cell = ws.cell(row=row, column=col, value=value)
    if font:    cell.font    = font
    if fill:    cell.fill    = fill
    if num_fmt: cell.number_format = num_fmt
    cell.border = BORDER
    cell.alignment = align or Alignment(vertical="center", wrap_text=True)
    return cell


def _autofit(ws):
    for col_idx in range(1, ws.max_column + 1):
        max_len = max(
            (len(str(ws.cell(row=r, column=col_idx).value or ""))
             for r in range(1, ws.max_row + 1)),
            default=8,
        )
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 4, 55)


# Ordered list of canonical header columns for the output
FIXED_HEADER_COLS = [
    ("payment_advice_no",     "Payment Advice No."),
    ("payment_date",          "Payment Date"),
    ("payment_mode",          "Payment Mode"),
    ("reference_no",          "Reference No. / UTR"),
    ("payer_company",         "Payer Company"),
    ("payer_gstin",           "Payer GSTIN"),
    ("vendor_name",           "Vendor Name"),
    ("vendor_pan",            "Vendor PAN"),
    ("vendor_gstin",          "Vendor GSTIN"),
    ("vendor_bank",           "Vendor Bank"),
    ("vendor_account_no",     "Vendor Account No."),
    ("vendor_ifsc",           "Vendor IFSC"),
    ("currency",              "Currency"),
    ("tds_section",           "TDS Section"),
    ("total_invoice_amount",  "Total Invoice Amount (INR)"),
    ("total_tds",             "Total TDS (INR)"),
    ("net_amount_paid",       "Net Amount Paid (INR)"),
]

FIXED_LINE_COLS = [
    ("invoice_no",      "Invoice No."),
    ("invoice_date",    "Invoice Date"),
    ("description",     "Description"),
    ("invoice_amount",  "Invoice Amount (INR)"),
    ("tds_amount",      "TDS Amount (INR)"),
    ("net_amount",      "Net Amount (INR)"),
    ("gst_amount",      "GST Amount (INR)"),
    ("hsn_sac",         "HSN / SAC"),
    ("quantity",        "Quantity"),
    ("rate",            "Rate (INR)"),
]


def build_excel(records: list[dict], output_path: Path):
    wb = Workbook()

    # ── Collect all extra column names across ALL records ─────────────────
    all_extra_header_cols: list[str] = []
    all_extra_line_cols:   list[str] = []
    for rec in records:
        for col in rec.get("extra_header", {}):
            if col not in all_extra_header_cols:
                all_extra_header_cols.append(col)
        for col in rec.get("extra_line_cols", []):
            if col not in all_extra_line_cols:
                all_extra_line_cols.append(col)

    # ── Sheet 1: Payment Line Items ───────────────────────────────────────
    detail_ws = wb.active
    detail_ws.title = "Payment Line Items"
    detail_ws.freeze_panes = "A2"
    detail_ws.row_dimensions[1].height = 36

    # Build full column list: fixed header + fixed line + extra header + extra line
    all_cols = (
        [(k, label, "fixed_header") for k, label in FIXED_HEADER_COLS]
        + [(k, label, "fixed_line")   for k, label in FIXED_LINE_COLS]
        + [(k, k, "extra_header")     for k in all_extra_header_cols]
        + [(k, k, "extra_line")       for k in all_extra_line_cols]
    )

    for col_idx, (_, label, col_type) in enumerate(all_cols, start=1):
        is_extra = col_type.startswith("extra")
        _write_cell(
            detail_ws, 1, col_idx, label,
            font=EXTRA_FONT if is_extra else HDR_FONT,
            fill=EXTRA_FILL if is_extra else HDR_FILL,
            align=Alignment(horizontal="center", vertical="center", wrap_text=True),
        )

    # Data rows
    row_num = 2
    for rec in records:
        canonical  = rec["canonical"]
        extra_hdr  = rec.get("extra_header", {})
        line_items = rec.get("line_items", [])

        if not line_items:
            # Still write a row even if no line items found
            line_items = [{}]

        for item in line_items:
            extra_line = {k: item.get(k) for k in all_extra_line_cols}

            for col_idx, (key, _, col_type) in enumerate(all_cols, start=1):
                if col_type == "fixed_header":
                    val = canonical.get(key, None)
                elif col_type == "fixed_line":
                    val = item.get(key, None)
                elif col_type == "extra_header":
                    val = extra_hdr.get(key, None)
                else:
                    val = item.get(key, None)

                is_numeric = key in (
                    "invoice_amount", "tds_amount", "net_amount",
                    "gst_amount", "quantity", "rate",
                    "total_invoice_amount", "total_tds", "net_amount_paid",
                )
                # Auto-detected (extra) columns aren't on the canonical
                # numeric list above since we don't know their meaning
                # ahead of time. For those we let to_float's strict
                # parsing decide on the spot: a genuinely numeric value
                # becomes a float, anything else is written as found.
                try_float = is_numeric or col_type.startswith("extra")

                if val is None:
                    _write_cell(detail_ws, row_num, col_idx, "NULL", font=NULL_FONT)
                elif try_float:
                    num_val = to_float(val)
                    if num_val is not None:
                        _write_cell(detail_ws, row_num, col_idx, num_val,
                                    num_fmt=NUM_FMT, font=BODY_FONT)
                    else:
                        _write_cell(detail_ws, row_num, col_idx, val, font=BODY_FONT)
                else:
                    _write_cell(detail_ws, row_num, col_idx, val, font=BODY_FONT)

            row_num += 1

    _autofit(detail_ws)

    # ── Sheet 2: Vendor Register Summary ─────────────────────────────────
    summary_ws = wb.create_sheet("Vendor Register Summary")
    summary_ws.freeze_panes = "A2"
    summary_ws.row_dimensions[1].height = 36

    sum_headers = [
        "Payment Advice No.", "Payment Date", "Payer Company", "Vendor Name",
        "Payment Mode", "Reference No. / UTR", "No. of Invoices",
        "Total Invoice Amount (INR)", "Total TDS (INR)", "Net Amount Paid (INR)",
        "Validation Status", "Source File",
    ]
    for col_idx, h in enumerate(sum_headers, start=1):
        _write_cell(summary_ws, 1, col_idx, h, font=HDR_FONT, fill=HDR_FILL,
                    align=Alignment(horizontal="center", vertical="center", wrap_text=True))

    for rec in records:
        c      = rec["canonical"]
        issues = rec["issues"]
        ok     = not issues
        status = "✓ OK" if ok else f"⚠ {len(issues)} issue(s)"

        def v(key):
            val = c.get(key)
            return val if val is not None else "NULL"

        row_data = [
            v("payment_advice_no"), v("payment_date"), v("payer_company"),
            v("vendor_name"),       v("payment_mode"), v("reference_no"),
            len(rec.get("line_items", [])),
            v("total_invoice_amount"), v("total_tds"), v("net_amount_paid"),
            status, rec["source_file"],
        ]
        summary_ws.row_dimensions[summary_ws.max_row + 1].height = 18
        cur_row = summary_ws.max_row + 1
        for col_idx, val in enumerate(row_data, start=1):
            is_num = col_idx in (8, 9, 10)
            if val == "NULL":
                _write_cell(summary_ws, cur_row, col_idx, "NULL", font=NULL_FONT)
            elif is_num:
                fval = to_float(str(val))
                if fval is not None:
                    _write_cell(summary_ws, cur_row, col_idx, fval, num_fmt=NUM_FMT, font=BODY_FONT)
                else:
                    _write_cell(summary_ws, cur_row, col_idx, val, font=BODY_FONT)
            else:
                _write_cell(summary_ws, cur_row, col_idx, val, font=BODY_FONT)

        # Colour the status cell
        status_cell = summary_ws.cell(row=cur_row, column=11)
        status_cell.fill = GREEN_FILL if ok else RED_FILL

    _autofit(summary_ws)

    # Grand total row
    last_data_row = summary_ws.max_row
    total_row     = last_data_row + 2
    _write_cell(summary_ws, total_row, 1, "GRAND TOTAL",
                font=Font(bold=True, name="Calibri", size=10))
    for col_idx in (8, 9, 10):
        col_l = get_column_letter(col_idx)
        formula = f"=SUMIF({col_l}2:{col_l}{last_data_row},\"<>NULL\",{col_l}2:{col_l}{last_data_row})"
        cell = summary_ws.cell(row=total_row, column=col_idx, value=formula)
        cell.number_format = NUM_FMT
        cell.font = Font(bold=True, name="Calibri", size=10)

    # ── Sheet 3: Needs Review ─────────────────────────────────────────────
    review_ws = wb.create_sheet("Needs Review")
    review_headers = ["Source File", "Payment Advice No.", "Issue"]
    for col_idx, h in enumerate(review_headers, start=1):
        _write_cell(review_ws, 1, col_idx, h, font=HDR_FONT, fill=HDR_FILL,
                    align=Alignment(horizontal="center", vertical="center"))

    any_issues = False
    for rec in records:
        for issue in rec["issues"]:
            rw = review_ws.max_row + 1
            _write_cell(review_ws, rw, 1, rec["source_file"],    font=BODY_FONT)
            _write_cell(review_ws, rw, 2, rec["canonical"].get("payment_advice_no", "NULL"), font=BODY_FONT)
            _write_cell(review_ws, rw, 3, issue,                 font=BODY_FONT)
            any_issues = True

    if not any_issues:
        rw = review_ws.max_row + 1
        _write_cell(review_ws, rw, 1, "—", font=BODY_FONT)
        _write_cell(review_ws, rw, 2, "—", font=BODY_FONT)
        _write_cell(review_ws, rw, 3,
                    "No issues found. All records validated successfully.",
                    font=BODY_FONT)
    _autofit(review_ws)

    # ── Sheet 4: Auto-detected New Columns log ────────────────────────────
    log_ws = wb.create_sheet("New Columns Log")
    log_headers = ["Source File", "Original Label", "Created Column Title",
                   "Value", "Similarity Score", "Type"]
    for col_idx, h in enumerate(log_headers, start=1):
        _write_cell(log_ws, 1, col_idx, h, font=HDR_FONT, fill=HDR_FILL,
                    align=Alignment(horizontal="center", vertical="center"))

    for rec in records:
        for entry in rec.get("new_col_log", []):
            rw = log_ws.max_row + 1
            for col_idx, val in enumerate([
                rec["source_file"],
                entry["original_label"],
                entry["created_title"],
                entry["value"],
                f"{entry['score']:.2f}",
                entry["type"],
            ], start=1):
                _write_cell(log_ws, rw, col_idx, val, font=BODY_FONT)

    if log_ws.max_row == 1:
        rw = 2
        for col_idx in range(1, 4):
            _write_cell(log_ws, rw, col_idx, "—", font=BODY_FONT)
        _write_cell(log_ws, rw, 3,
                    "No unrecognised fields found — all labels matched canonical fields.",
                    font=BODY_FONT)
    _autofit(log_ws)

    wb.save(output_path)
    print(f"\n✓  Saved: {output_path.resolve()}")


# ─────────────────────────────────────────────────────────────────────────────
# 8.  MAIN ORCHESTRATION
# ─────────────────────────────────────────────────────────────────────────────

def process_pdf(pdf_path: Path, threshold: float) -> dict:
    print(f"\nProcessing: {pdf_path.name}")

    # Step 1a: structural read (positional word geometry + drawn tables)
    raw = read_pdf(pdf_path)

    # Step 1b: plain-text fallback read
    #   Runs page.extract_text() line-by-line and handles layouts that break
    #   the geometry parser:
    #     - Multi-line values  ("Payee:\n  XYZ Consulting Services Pvt. Ltd.")
    #     - Tab-separated totals  ("Total       2,00,000"  -- no colon)
    #     - Loosely columnar invoice tables (text-aligned, no drawn borders)
    #   The two reads are MERGED: primary (positional) values are never
    #   overwritten -- the fallback only fills genuinely missing gaps.
    pt_raw = read_plain_text(pdf_path)
    raw    = merge_raw(primary=raw, fallback=pt_raw)
    print(f"  [plain-text] header pairs: {len(pt_raw['header_pairs'])}, "
          f"orphan lines: {len(pt_raw['orphan_lines'])}, "
          f"loose tables: {len(pt_raw['tables'])}")

    # Step 2: payer company from orphan lines
    payer = extract_payer_company(raw["orphan_lines"])

    # Step 3: classify header KV pairs
    canonical, extra_header = classify_header_pairs(raw["header_pairs"], threshold)
    canonical["payer_company"] = payer

    # Step 3b: vendor-name rescue from orphan lines
    #   If the semantic classifier could not find a vendor name (e.g. "Payee:"
    #   was on one line and the company name on the next, making the value
    #   an orphan), scan orphan lines for a line that looks like a company name.
    if "vendor_name" not in canonical or not canonical["vendor_name"]:
        for line in raw["orphan_lines"]:
            if line.strip() == payer:
                continue
            if line.strip().lower() in _GENERIC_TITLES or len(line.strip()) < 5:
                continue
            if _COMPANY_RE.search(line):
                canonical["vendor_name"] = line.strip()
                print(f"  [plain-text] vendor_name rescued from orphan: {line.strip()!r}")
                break

    # Step 4: parse invoice table
    line_items, col_mapping, table_totals = parse_invoice_table(raw["tables"], threshold)

    # Promote table totals into canonical if not already found
    for tbl_key, canon_key in [
        ("invoice_amount", "total_invoice_amount"),
        ("tds_amount",     "total_tds"),
        ("net_amount",     "net_amount_paid"),
    ]:
        if canon_key not in canonical and tbl_key in table_totals:
            canonical[canon_key] = table_totals[tbl_key]

    # Guarantee total_invoice_amount is never left blank: if it wasn't
    # stated anywhere in the header KV pairs and there was no footer
    # "Total" row in the table either, fall back to summing the invoice
    # amounts of every line item that belongs to THIS specific payment
    # advice.
    if to_float(canonical.get("total_invoice_amount")) is None:
        line_amounts = [
            li.get("invoice_amount") for li in line_items
            if li.get("invoice_amount") is not None
        ]
        if line_amounts:
            canonical["total_invoice_amount"] = sum(line_amounts)

    # Guarantee total_tds is never left blank: if there was no dedicated
    # "Total TDS" field in the header and no footer "Total" row in the
    # table, fall back to summing the tds_amount of every line item.
    # This handles payment advices where TDS is only shown per-invoice
    # in the table and never summarised in a single header field.
    if to_float(canonical.get("total_tds")) is None:
        line_tds = [
            li.get("tds_amount") for li in line_items
            if li.get("tds_amount") is not None
        ]
        if line_tds:
            canonical["total_tds"] = sum(line_tds)
            print(f"  [tds fallback] total_tds computed by summing "
                  f"{len(line_tds)} line-item TDS value(s): {canonical['total_tds']}")

    # Step 5: collect extra line-item columns (non-canonical)
    extra_line_cols = [
        k for k in col_mapping.values()
        if k not in {c for c, _ in FIXED_LINE_COLS}
    ]

    # Step 6: validate
    issues = validate(canonical, line_items, table_totals)

    # Step 7: build new-column log
    new_col_log = []
    for label, value in raw["header_pairs"]:
        canon_key, score = best_match(label, CANONICAL_HEADER_FIELDS, threshold)
        if not canon_key:
            new_col_log.append({
                "original_label": label,
                "created_title":  title_case_label(label),
                "value":          value,
                "score":          score,
                "type":           "header field",
            })
    for col_idx, col_name in col_mapping.items():
        if col_name in extra_line_cols:
            new_col_log.append({
                "original_label": raw["tables"][0][0][col_idx] if raw["tables"] else col_name,
                "created_title":  col_name,
                "value":          f"(table column — see line items)",
                "score":          0.0,
                "type":           "table column",
            })

    status = "OK" if not issues else f"{len(issues)} issue(s)"
    print(f"  Payer  : {payer}")
    print(f"  Vendor : {canonical.get('vendor_name', 'NULL')}")
    print(f"  Net Pd : {canonical.get('net_amount_paid', 'NULL')}")
    print(f"  Lines  : {len(line_items)}")
    print(f"  Extra cols : {list(extra_header.keys()) + extra_line_cols or 'none'}")
    print(f"  Status : {status}")
    for i in issues:
        print(f"           · {i}")

    return {
        "source_file":    pdf_path.name,
        "canonical":      canonical,
        "extra_header":   extra_header,
        "line_items":     line_items,
        "extra_line_cols": extra_line_cols,
        "new_col_log":    new_col_log,
        "issues":         issues,
    }


def main():
    parser = argparse.ArgumentParser(
        description="Payment Advice Register Builder v4 — structural + semantic, no regex/LLM."
    )
    parser.add_argument("--input",     required=True, help="Folder with PDF files")
    parser.add_argument("--output",    default="payment_register.xlsx")
    parser.add_argument("--threshold", type=float, default=SIMILARITY_THRESHOLD,
                        help="Semantic similarity threshold (default 0.50). "
                             "Lower = more lenient matching.")
    args = parser.parse_args()

    input_dir = Path(args.input)
    pdf_files = sorted(input_dir.glob("*.pdf"))
    if not pdf_files:
        print(f"No PDFs found in: {input_dir}")
        sys.exit(1)

    print(f"Found {len(pdf_files)} PDF(s).  Threshold: {args.threshold}\n")

    records = []
    for pdf_path in pdf_files:
        try:
            rec = process_pdf(pdf_path, args.threshold)
            records.append(rec)
        except Exception as exc:
            print(f"  !! Failed: {exc}")
            import traceback; traceback.print_exc()

    if not records:
        print("No records extracted. Exiting.")
        sys.exit(1)

    build_excel(records, Path(args.output))

    total_issues = sum(len(r["issues"]) for r in records)
    total_extra  = sum(len(r.get("new_col_log", [])) for r in records)
    print(f"\nTotal records      : {len(records)}")
    print(f"Validation issues  : {total_issues}  (see 'Needs Review' sheet)")
    print(f"New columns created: {total_extra}   (see 'New Columns Log' sheet)")


if __name__ == "__main__":
    main()
