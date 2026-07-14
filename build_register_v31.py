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
    pip install pdfplumber sentence-transformers openpyxl scikit-learn numpy pyyaml

CONFIG
    Settings that used to be hardcoded (similarity thresholds, the embedding
    model name, validation tolerance, Excel colors/fonts/sheet names, the
    output column layout, and the default output filename) now live in
    config.yaml, which this script loads from its own folder by default.
    Use --config to point at a different YAML file.

USAGE
    python build_register_v22.py --input ./pdfs --output payment_register.xlsx
    python build_register_v22.py --input ./pdfs --output payment_register.xlsx --threshold 0.45
    python build_register_v22.py --input ./pdfs --config ./my_config.yaml
"""

import argparse
import re
import sys
from pathlib import Path
from collections import defaultdict

import yaml
import pdfplumber
import numpy as np
from sklearn.metrics.pairwise import cosine_similarity
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

# ─────────────────────────────────────────────────────────────────────────────
# CONFIG  (loaded from config.yaml — see --config to point elsewhere)
#
#   Every tunable value the script uses — thresholds, model name, Excel
#   styling, sheet names, output column layout, default output filename,
#   and every label/column matching table (exact-match aliases, canonical
#   field descriptions, trigger word lists, the company-name regex, and the
#   transaction-nature pivot lookups) — lives in the YAML file so it can be
#   changed without touching this script.
# ─────────────────────────────────────────────────────────────────────────────

DEFAULT_CONFIG_PATH = Path(__file__).resolve().parent / "config.yaml"


def load_config(config_path: Path = DEFAULT_CONFIG_PATH) -> dict:
    try:
        with open(config_path, "r", encoding="utf-8") as f:
            return yaml.safe_load(f) or {}
    except FileNotFoundError:
        print(f"ERROR: config file not found: {config_path}")
        sys.exit(1)
    except yaml.YAMLError as exc:
        print(f"ERROR: could not parse config file {config_path}: {exc}")
        sys.exit(1)


# Loaded once at import time using the default path so all module-level
# constants below (SIMILARITY_THRESHOLD, TOLERANCE, etc.) can be populated
# exactly as before. If --config points somewhere else, main() reloads it
# and re-populates these same globals before any PDF is processed.
CONFIG = load_config()


def apply_config(cfg: dict) -> None:
    """Populate module-level constants from a config dict (used at import
    time with the default config, and again from main() if --config was
    passed a different path)."""
    global SIMILARITY_THRESHOLD, TABLE_PICK_THRESHOLD, TOLERANCE, _TAB_GAP
    global EMBEDDING_MODEL_NAME, DEFAULT_OUTPUT_FILENAME
    global HDR_FILL, HDR_FONT, EXTRA_FILL, EXTRA_FONT, NULL_FONT
    global RED_FILL, GREEN_FILL, BODY_FONT
    global SHEET_DETAIL, SHEET_SUMMARY, SHEET_REVIEW, SHEET_LOG
    global FIXED_HEADER_COLS, FIXED_LINE_COLS
    global CANONICAL_HEADER_FIELDS, CANONICAL_TABLE_COLUMNS
    global HEADER_ALIASES, TABLE_ALIASES
    global _NEXT_LINE_LABELS, _SUMMARY_LINE_MAP, _COMPANY_RE
    global _GENERIC_TITLES, _FOOTER_TRIGGERS, _SUMMARY_TRIGGERS, _CURRENCY_TOKENS
    global _TRANSACTION_NATURE_ALIASES, _TN_ROW_ALIASES, _TN_AMOUNT_KEYS

    thresholds = cfg.get("thresholds", {})
    SIMILARITY_THRESHOLD  = thresholds.get("similarity_threshold", 0.50)
    TABLE_PICK_THRESHOLD  = thresholds.get("table_pick_threshold", 0.30)
    TOLERANCE             = thresholds.get("validation_tolerance", 1.0)

    _TAB_GAP = cfg.get("parsing", {}).get("tab_gap", 3)

    EMBEDDING_MODEL_NAME = cfg.get("model", {}).get("name", "all-MiniLM-L6-v2")

    DEFAULT_OUTPUT_FILENAME = cfg.get("output", {}).get(
        "default_filename", "payment_register.xlsx"
    )

    excel_cfg   = cfg.get("excel", {})
    colors      = excel_cfg.get("colors", {})
    font_name   = excel_cfg.get("font_name", "Calibri")
    font_size   = excel_cfg.get("font_size", 10)

    HDR_FILL    = PatternFill("solid", fgColor=colors.get("header_fill", "1F3864"))
    HDR_FONT    = Font(bold=True, color=colors.get("header_font", "FFFFFF"),
                        name=font_name, size=font_size)
    EXTRA_FILL  = PatternFill("solid", fgColor=colors.get("extra_fill", "E2EFDA"))
    EXTRA_FONT  = Font(bold=True, color=colors.get("extra_font", "375623"),
                        name=font_name, size=font_size)
    NULL_FONT   = Font(color=colors.get("null_font", "9E9E9E"), italic=True,
                        name=font_name, size=font_size)
    RED_FILL    = PatternFill("solid", fgColor=colors.get("red_fill", "FFC7CE"))
    GREEN_FILL  = PatternFill("solid", fgColor=colors.get("green_fill", "C6EFCE"))
    BODY_FONT   = Font(name=font_name, size=font_size)

    sheets        = excel_cfg.get("sheets", {})
    SHEET_DETAIL  = sheets.get("detail", "Payment Line Items")
    SHEET_SUMMARY = sheets.get("summary", "Vendor Register Summary")
    SHEET_REVIEW  = sheets.get("review", "Needs Review")
    SHEET_LOG     = sheets.get("log", "New Columns Log")

    columns_cfg = excel_cfg.get("columns", {})
    FIXED_HEADER_COLS = [tuple(pair) for pair in columns_cfg.get("header", [])] or [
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
    FIXED_LINE_COLS = [tuple(pair) for pair in columns_cfg.get("line_items", [])] or [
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

    matching = cfg.get("matching", {})
    CANONICAL_HEADER_FIELDS = matching.get("canonical_header_fields", {})
    CANONICAL_TABLE_COLUMNS = matching.get("canonical_table_columns", {})
    HEADER_ALIASES          = matching.get("header_aliases", {})
    TABLE_ALIASES           = matching.get("table_aliases", {})
    _NEXT_LINE_LABELS       = set(matching.get("next_line_labels", []))
    _SUMMARY_LINE_MAP       = [tuple(pair) for pair in matching.get("summary_line_map", [])]
    _COMPANY_RE             = re.compile(matching.get("company_regex", r"(?!)"), re.I)
    _GENERIC_TITLES         = set(matching.get("generic_titles", []))
    _FOOTER_TRIGGERS        = set(matching.get("footer_triggers", []))
    _SUMMARY_TRIGGERS       = set(matching.get("summary_triggers", []))
    _CURRENCY_TOKENS        = tuple(matching.get("currency_tokens", []))
    _TRANSACTION_NATURE_ALIASES = set(matching.get("transaction_nature_aliases", []))
    _TN_ROW_ALIASES         = matching.get("tn_row_aliases", {})
    _TN_AMOUNT_KEYS         = set(matching.get("tn_amount_keys", []))


apply_config(CONFIG)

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

# HEADER_ALIASES is set by apply_config() from config.yaml (matching.header_aliases)

# TABLE_ALIASES is set by apply_config() from config.yaml (matching.table_aliases)

# ─────────────────────────────────────────────────────────────────────────────
# 0b.  CANONICAL FIELD DESCRIPTIONS  (for embedding similarity fallback)
#
#  These are only consulted when the exact alias lookup above returns nothing.
#  They are deliberately verbose — more synonyms in the description = better
#  cosine similarity for uncommon variations not yet in the alias table.
# ─────────────────────────────────────────────────────────────────────────────

# Header-level canonical fields  (key-value pairs in the document header)
# CANONICAL_HEADER_FIELDS is set by apply_config() from config.yaml (matching.canonical_header_fields)

# Invoice table canonical columns
# CANONICAL_TABLE_COLUMNS is set by apply_config() from config.yaml (matching.canonical_table_columns)

# SIMILARITY_THRESHOLD is set by apply_config() from config.yaml (thresholds.similarity_threshold)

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
            _model = SentenceTransformer(EMBEDDING_MODEL_NAME)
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
    # Strip a leading row enumerator ("A.", "3)", "iii.", ...) before any
    # matching happens. This is purely structural (see _ENUM_PREFIX_RE) and
    # is a no-op when no such prefix is present, so labels/PDFs that never
    # had this pattern are byte-for-byte unaffected.
    label = _strip_enumerator_prefix(label)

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

    # A label rebuilt word-by-word from x-positions (rather than read as
    # one continuous string) reports "/" as its own word with ordinary
    # gaps on both sides, e.g. "UTR / Ref No" instead of "UTR/Ref No".
    # Collapsing " / " -> "/" lets such labels still hit the SAME exact
    # alias entries (e.g. "utr/ref no") that a normally-typed label would,
    # without changing what either normal form matches.
    norm_no_slash_space = re.sub(r"\s*/\s*", "/", norm)

    alias_table = (
        HEADER_ALIASES
        if canonical_dict is CANONICAL_HEADER_FIELDS
        else TABLE_ALIASES
    )
    for candidate in (norm, norm_no_paren, norm_no_slash_space):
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


# Matches a leading list/row enumerator: a single letter, 1-2 digits, or a
# short roman numeral, followed by '.', ')' or ']' and whitespace.
# Examples this strips:  "A. ", "b) ", "(C) ", "3. ", "12) ", "iii. ", "IV) "
# This is a STRUCTURAL pattern (any enumerator), not a lookup table of
# specific letters — it never inspects what the enumerator's value is, so
# it generalises to numbered/roman/lettered/bracketed schemes alike without
# needing per-letter cases.
_ENUM_PREFIX_RE = re.compile(
    r"^\s*[\(\[]?"                       # optional opening bracket
    r"(?:[A-Za-z]|[0-9]{1,2}|[ivxlcIVXLC]{1,4})"  # letter, small number, or roman numeral
    r"[\.\)\]]"                          # closing punctuation
    r"\s+"                               # must be followed by a space (so "A.Ltd" isn't touched)
)


def _strip_enumerator_prefix(text: str) -> str:
    """
    Remove a leading row/list enumerator like 'A.', '(b)', '3)', 'iii.' from
    a label BEFORE it is used for matching (exact-alias or embedding).

    This only strips a prefix that is followed by whitespace, so genuine
    label content that happens to start with a letter+period but no space
    (e.g. a stray OCR artifact) is left untouched. It also only strips once
    (not recursively), so a legitimately punctuated label is not over-eaten.

    IMPORTANT: this must only be applied to a working copy used for
    matching/classification. The original raw_label (used for the "New
    Columns Log" sheet and any other display/output) must stay untouched
    so existing outputs for PDFs that don't have this prefix pattern are
    completely unaffected.
    """
    if not text:
        return text
    return _ENUM_PREFIX_RE.sub("", text, count=1)


def _split_into_cells(line_words: list, gap_threshold: float) -> list[list]:
    """
    Split a single line's words into groups ("cells") wherever the
    horizontal gap between consecutive words is >= gap_threshold.
    Returns a list of word-groups, left to right.
    """
    if not line_words:
        return []
    cells = [[line_words[0]]]
    for prev, cur in zip(line_words, line_words[1:]):
        gap = cur["x0"] - prev["x1"]
        if gap >= gap_threshold:
            cells.append([cur])
        else:
            cells[-1].append(cur)
    return cells


def _norm_for_alias_lookup(text: str) -> str:
    """
    Normalise a candidate label the same basic way best_match() does
    (lower-case, collapse whitespace, strip trailing punctuation), PLUS
    one extra step specific to labels reconstructed word-by-word from
    x-positions: pdfplumber reports "/" as its own word with ordinary
    word-gaps on either side, so a label like "UTR / Ref No" comes out
    of word-position reconstruction with spaces around the slash, even
    though the alias table (and most PDFs typed as flowing text) has it
    as "utr/ref no" with none. Collapsing " / " -> "/" here — only in
    the functions that rebuild labels from individual words — lets
    those labels reach the SAME alias entries best_match() already
    defines, without changing best_match() itself or any colon-based
    label that was never split word-by-word in the first place.
    """
    norm = re.sub(r"\s+", " ", text.lower().strip().rstrip(".:"))
    norm = re.sub(r"\s*/\s*", "/", norm)
    return norm


def _extract_label_value_grid_rows(
    sorted_ys: list,
    line_words_by_y: dict,
    in_table_y: set,
    gap_threshold: float,
) -> tuple[list[tuple], set]:
    """
    Find label-row -> value-row pairs that form an undrawn grid, e.g.:

        Beneficiary Bank   Account Number   IFSC Code   TDS Section
        HDFC Bank Ltd.     50200048291766   HDFC0001247 194C

    extract_tables() only finds grids with drawn lines/borders; this
    catches the same shape when the PDF has none. A row only qualifies as
    a "label row" if splitting it into gap-separated cells produces 2+
    cells and EVERY cell's text is a recognised entry in HEADER_ALIASES
    (cheap exact lookup, no embedding cost) — this is what keeps ordinary
    prose lines from being mistaken for a label row.

    The very next line is then split into the SAME number of cells by
    assigning each of its words to the label cell whose start x-position
    is nearest (handles value columns that aren't exactly the same width
    as their label).

    Returns (header_pairs, consumed_y) — consumed_y holds both the label
    row's and the value row's y-keys so the normal per-line scan skips
    them afterwards.
    """
    pairs: list[tuple] = []
    consumed: set = set()

    available = [y for y in sorted_ys if y not in in_table_y]
    for idx, y in enumerate(available):
        if y in consumed:
            continue
        if idx + 1 >= len(available):
            break
        y_next = available[idx + 1]
        if y_next in consumed:
            continue

        label_words = line_words_by_y[y]
        label_cells = _split_into_cells(label_words, gap_threshold)
        # Require 3+ cells. A 2-cell label row (e.g. "FROM   TO") is
        # exactly the shape _extract_side_by_side_blocks() is responsible
        # for — that pass also stacks a full multi-line value block under
        # each label rather than just the single next line this pass
        # reads, so a 2-cell row must be left for it to handle instead of
        # being claimed (and only half-handled) here first.
        if len(label_cells) < 3:
            continue

        cell_labels = []
        all_known = True
        for cell in label_cells:
            text = " ".join(w["text"] for w in cell).strip().rstrip(":").strip()
            norm = _norm_for_alias_lookup(text)
            if norm not in HEADER_ALIASES:
                all_known = False
                break
            cell_labels.append(text)
        if not all_known:
            continue

        value_words = line_words_by_y[y_next]
        if not value_words:
            continue
        # Anchor x-position of each label cell = its first word's x0.
        anchors = [cell[0]["x0"] for cell in label_cells]
        value_groups: list[list] = [[] for _ in label_cells]
        for w in value_words:
            nearest = min(range(len(anchors)), key=lambda i: abs(anchors[i] - w["x0"]))
            value_groups[nearest].append(w)

        # Require every label cell to have picked up at least one value
        # word — a partial/garbled alignment is worse than no match.
        if any(not g for g in value_groups):
            continue

        for label, group in zip(cell_labels, value_groups):
            value = " ".join(w["text"] for w in sorted(group, key=lambda w: w["x0"])).strip()
            if label and value:
                pairs.append((label, value))

        consumed.add(y)
        consumed.add(y_next)

    return pairs, consumed


def _extract_side_by_side_blocks(
    sorted_ys: list,
    line_words_by_y: dict,
    in_table_y: set,
    already_consumed: set,
    gap_threshold: float,
    page_width: float,
) -> tuple[list[tuple], set]:
    """
    Find two-column header blocks like:

        FROM                          TO
        Meridian Infrastructure Ltd.  Suryavanshi Electricals Pvt.
        Plot No. 14, Sector 44,       B-47, Industrial Area Phase 2,
        Gurugram, Haryana - 122003    Noida, Uttar Pradesh - 201301
        GSTIN: 06AABCM1234F1Z5        PAN: AATCS8821K
                                       GSTIN: 09AATCS8821K1ZP

    A trigger row is exactly 2 cells (gap-split), both of which resolve
    via HEADER_ALIASES to a canonical field — e.g. "FROM" -> payer_company,
    "TO" -> vendor_name. Once found, every following line up to the next
    blank gap / table / new trigger row is split at the midpoint between
    the two trigger words and routed entirely to its own side, so an
    address or a "GSTIN:" line under the LEFT company never bleeds into
    the RIGHT company's fields and vice versa.

    The first non-empty line under each side becomes that side's company
    name. Any subsequent colon-bearing line on a side is classified
    independently (so "GSTIN:" under the left side becomes payer_gstin,
    under the right side becomes vendor_gstin — never merged).

    Returns (header_pairs, consumed_y).
    """
    pairs: list[tuple] = []
    consumed: set = set()

    available = [y for y in sorted_ys if y not in in_table_y and y not in already_consumed]
    i = 0
    while i < len(available):
        y = available[i]
        line_words = line_words_by_y[y]
        cells = _split_into_cells(line_words, gap_threshold)

        if len(cells) == 2:
            left_text = " ".join(w["text"] for w in cells[0]).strip().rstrip(":").strip()
            right_text = " ".join(w["text"] for w in cells[1]).strip().rstrip(":").strip()
            left_norm = _norm_for_alias_lookup(left_text)
            right_norm = _norm_for_alias_lookup(right_text)

            # Both sides must be single recognised trigger words/phrases —
            # this is what stops an ordinary two-column KV line (already
            # handled by the main colon pass) from being mistaken for the
            # start of a side-by-side block.
            if (left_norm in HEADER_ALIASES and right_norm in HEADER_ALIASES
                    and len(cells[0]) <= 2 and len(cells[1]) <= 2):
                left_field = HEADER_ALIASES[left_norm]
                right_field = HEADER_ALIASES[right_norm]
                midpoint = (cells[0][-1]["x1"] + cells[1][0]["x0"]) / 2

                consumed.add(y)
                left_lines: list[str] = []
                right_lines: list[str] = []

                j = i + 1
                while j < len(available):
                    y2 = available[j]
                    # Stop the block at a visible gap (a new section likely
                    # starts after a blank row) — approximate by checking
                    # the y-distance jump against neighbouring spacing.
                    words2 = line_words_by_y[y2]
                    left_words  = [w for w in words2 if w["x1"] <= midpoint]
                    right_words = [w for w in words2 if w["x0"] > midpoint]

                    # A line with words on BOTH sides being a fresh
                    # two-cell trigger row signals a new block starting —
                    # stop here without consuming it.
                    new_cells = _split_into_cells(words2, gap_threshold)
                    if len(new_cells) == 2:
                        lt = _norm_for_alias_lookup(
                            " ".join(w["text"] for w in new_cells[0]))
                        rt = _norm_for_alias_lookup(
                            " ".join(w["text"] for w in new_cells[1]))
                        if lt in HEADER_ALIASES and rt in HEADER_ALIASES:
                            break

                    if not left_words and not right_words:
                        break

                    if left_words:
                        left_lines.append(
                            " ".join(w["text"] for w in sorted(left_words, key=lambda w: w["x0"])).strip()
                        )
                    if right_words:
                        right_lines.append(
                            " ".join(w["text"] for w in sorted(right_words, key=lambda w: w["x0"])).strip()
                        )
                    consumed.add(y2)
                    j += 1

                def _process_side(field_key: str, side_lines: list[str]):
                    if not side_lines:
                        return
                    # First line is the company/party name itself. We must
                    # hand back a NATURAL-LANGUAGE label here, not the raw
                    # canonical key string ("payer_company") — every label
                    # in header_pairs gets re-run through best_match() by
                    # classify_header_pairs() later, and a key with an
                    # underscore never matches HEADER_ALIASES (which only
                    # has space-separated phrases like "payer company"),
                    # so it would otherwise fall through to the embedding
                    # model for no reason. Reuse whatever alias phrase
                    # already maps to this canonical key instead of
                    # hardcoding one.
                    label_text = next(
                        (k for k, v in HEADER_ALIASES.items() if v == field_key),
                        field_key,
                    )
                    pairs.append((label_text, side_lines[0]))
                    # Any further line that itself contains "Label: value"
                    # (e.g. "GSTIN: 06AABCM1234F1Z5") is classified on its
                    # own — this is what keeps each side's GSTIN/PAN/etc.
                    # from merging with the other side's.
                    #
                    # A handful of fields (currently just GSTIN) have BOTH
                    # a payer_* and a vendor_* canonical key, but only one
                    # generic alias entry (e.g. "gstin" -> vendor_gstin,
                    # since most single-column PDFs only ever show the
                    # vendor's). Inside a side-by-side block we know which
                    # side we're on from field_key itself, so remap a
                    # vendor_* hit found on the side whose trigger resolved
                    # to a payer_* field (and vice versa) to the sided
                    # counterpart, when one exists.
                    side_is_payer = field_key.startswith("payer_")
                    for ln in side_lines[1:]:
                        colon_pos = ln.find(":")
                        if colon_pos > 0:
                            sub_label = ln[:colon_pos].strip()
                            sub_value = ln[colon_pos + 1:].strip()
                            if not sub_label or not sub_value:
                                continue
                            norm = _norm_for_alias_lookup(sub_label)
                            resolved = HEADER_ALIASES.get(norm)
                            if resolved and resolved.startswith("vendor_") and side_is_payer:
                                sided = "payer_" + resolved[len("vendor_"):]
                                if sided in CANONICAL_HEADER_FIELDS:
                                    # Emit a natural-language label the
                                    # alias table itself already maps to
                                    # `sided` (e.g. "payer gstin"), rather
                                    # than the raw canonical key string —
                                    # classify_header_pairs() re-runs
                                    # best_match() on whatever label we
                                    # hand back, so it must stay in the
                                    # same alias-friendly format as every
                                    # other label in this file.
                                    pairs.append((f"payer {sided[len('payer_'):]}", sub_value))
                                    continue
                            pairs.append((sub_label, sub_value))

                _process_side(left_field, left_lines)
                _process_side(right_field, right_lines)

                i = j
                continue

        i += 1

    return pairs, consumed


def detect_borderless_table(
    page,
    words: list[dict],
    already_in_table_y: set,
) -> list[list[str]]:
    """
    Detect and extract an invoice table that has NO drawn borders or grid
    lines — i.e. the kind pdfplumber's extract_tables() cannot find because
    there are no lines/rectangles to anchor on.

    The core challenge with borderless tables is that PDF generators sometimes
    render column header text with zero inter-column spacing, causing adjacent
    header words to touch and be merged by pdfplumber's word extractor (e.g.
    "(INR)TDS", "(INRN)et"). The data rows below are always clean though — each
    cell is well-separated from neighbouring ones by whitespace.

    Strategy
    --------
    1.  Re-extract words with tight tolerances (x_tolerance=3) for better
        individual-word separation than the main reader uses.
    2.  Group words into lines by Y-position.
    3.  Find the HEADER ROW: scan each line for individual words (not merged
        cells) that are known TABLE_ALIASES / CANONICAL_TABLE_COLUMNS terms.
        A line qualifies as a header when ≥3 distinct column-header words are
        found. This works even when those words are merged together in the
        extracted text, because we match each word's text independently.
    4.  Derive COLUMN ANCHORS from the data rows below the header — not from
        the header itself — by clustering all word x0 positions into groups
        separated by gaps wider than a minimum column width. This is robust
        against header text that is smashed together.
    5.  Assign every word on every data row to the nearest column anchor.
        Concatenate same-column words left-to-right.
    6.  Reconstruct header cell text by the same anchor assignment applied
        to the header line's individual words.
    7.  Collect rows until: a large vertical gap (section break), a footer
        trigger word (Total, Amount in Words, etc.), or page end.
    8.  Return a 2-D list of strings compatible with parse_invoice_table().

    Parameters
    ----------
    page               : pdfplumber page object.
    words              : words already extracted by read_pdf (used only for
                         line-grouping; we re-extract with tighter tolerances
                         internally for column detection).
    already_in_table_y : Y buckets claimed by drawn tables (skip these).

    Returns
    -------
    A 2-D list [[header_cell, ...], [data_cell, ...], ...] or [] when no
    borderless table is found.
    """
    if not words:
        return []

    # ── Step 1: re-extract words with tight tolerances ──────────────────────
    # Tight x_tolerance=3 keeps adjacent column header words separate where
    # the standard x_tolerance=5 would merge them.
    tight_words = page.extract_words(
        x_tolerance=3,
        y_tolerance=3,
        keep_blank_chars=False,
        use_text_flow=False,
    )
    if not tight_words:
        return []

    # ── Step 2: group tight words into lines by Y bucket ────────────────────
    Y_TOL = 4
    lines_by_y: dict[int, list[dict]] = defaultdict(list)
    for w in tight_words:
        y_bucket = round(w["top"] / Y_TOL) * Y_TOL
        if y_bucket not in already_in_table_y:
            lines_by_y[y_bucket].append(w)

    sorted_ys = sorted(lines_by_y)
    line_words_by_y = {
        y: sorted(lines_by_y[y], key=lambda w: w["x0"]) for y in sorted_ys
    }

    # ── Step 3: find the header row ─────────────────────────────────────────
    # Known column-header vocabulary — individual words from TABLE_ALIASES keys
    # and CANONICAL_TABLE_COLUMNS descriptions, lower-cased.
    _HDR_VOCAB = {
        "invoice", "inv", "date", "description", "desc", "particulars",
        "narration", "gross", "amount", "amt", "tds", "net", "payable",
        "hsn", "sac", "qty", "quantity", "rate", "gst", "igst", "cgst",
        "sgst", "tax", "no", "no.", "number", "bill", "ref", "doc",
        "voucher", "details", "item", "purpose", "value", "deduction",
        "deducted", "less", "paid", "payment", "basic",
    }
    # At least one of these AMOUNT-class words must appear to distinguish an
    # invoice table header from a KV label row (e.g. "Payment Advice No |
    # Payment Date | Payment Mode | UTR/Ref No" has 4 vocab hits but zero
    # amount words, so it is correctly rejected as a KV row, not a table header).
    _AMOUNT_VOCAB = {
        "gross", "amt", "amount", "tds", "net", "gst", "igst", "cgst",
        "sgst", "tax", "payable", "quantity", "qty", "rate", "value",
        "deduction", "deducted",
    }

    def _header_word_matches(y: int) -> tuple[int, bool]:
        """Return (vocab_count, has_amount_word) for the line at y."""
        vocab_seen  = set()
        amount_seen = set()
        for w in line_words_by_y[y]:
            # Strip merged artefacts like "(INR)TDS" → check each alphabetic
            # token inside the word string individually.
            raw = re.sub(r"[^a-zA-Z/.]", " ", w["text"])
            for tok in raw.split():
                t = tok.lower().rstrip(".")
                if t in _HDR_VOCAB:
                    vocab_seen.add(t)
                if t in _AMOUNT_VOCAB:
                    amount_seen.add(t)
        return len(vocab_seen), bool(amount_seen)

    header_y: int | None = None
    for y in sorted_ys:
        lw = line_words_by_y[y]
        if len(lw) < 3:
            continue
        n_vocab, has_amount = _header_word_matches(y)
        if n_vocab >= 3 and has_amount:
            header_y = y
            break

    if header_y is None:
        return []

    # ── Step 4: derive column anchors from the header row ────────────────────
    # Walk header words left-to-right. A new column starts when the word is a
    # known column-starter token AND the gap from the previous word's right
    # edge exceeds MIN_COL_GAP. This is robust against adjacent header words
    # that are merged by the PDF renderer (e.g. "(INR)TDS") because we only
    # open a new column on a recognised vocabulary token after a visible gap.
    _COL_STARTERS = {
        "invoice", "inv", "bill", "description", "desc", "particulars",
        "narration", "gross", "tds", "net", "gst", "igst", "cgst", "sgst",
        "hsn", "sac", "qty", "quantity", "rate", "amount", "amt",
        "details", "item", "purpose", "deduction", "deducted",
    }
    page_width  = page.width
    MIN_COL_GAP = max(page_width * 0.03, 12)

    col_anchors: list[float] = []
    prev_x1 = 0.0
    for w in line_words_by_y[header_y]:
        tok = re.sub(r"[^a-zA-Z]", "", w["text"]).lower()
        gap = w["x0"] - prev_x1
        is_starter     = tok in _COL_STARTERS
        starts_new_col = is_starter and (gap > MIN_COL_GAP or not col_anchors)
        if starts_new_col:
            col_anchors.append(w["x0"])
        prev_x1 = w["x1"]

    n_cols = len(col_anchors)
    if n_cols < 3:
        return []   # not enough columns to be an invoice table

    # ── Step 5: assign words → columns ──────────────────────────────────────
    # For text columns (everything left of the last numeric anchor), a word
    # that lands in the rightmost column but is NOT a real amount token
    # (i.e. it's a word or a bare digit like "4" or "8" from "Floors 4 to 8")
    # is pulled back into the description column. This keeps description text
    # that overflows rightward from bleeding into the amounts column.
    def _is_amount_token(text: str) -> bool:
        """True only for real currency amounts: must have a comma or decimal
        AND be longer than 3 chars — excludes bare digits like 4 or 8."""
        cleaned = re.sub(r"[\s₹$]", "", text)
        has_sep = "," in cleaned or "." in cleaned
        return bool(re.fullmatch(r"[\d,\.]+", cleaned)) and has_sep and len(cleaned) > 3

    # The last col index is treated as the "amounts" zone; everything before
    # it is the "text" zone. Description is typically the second-to-last text
    # column (col index n_cols-2 when there's one amounts cluster, or we just
    # use the last non-amount anchor).
    LAST_TEXT_COL  = n_cols - 2   # description column index (may be -1 if only 2 cols)
    FIRST_AMT_COL  = n_cols - 1

    def _row_from_y(y: int) -> list[str]:
        cells = [""] * n_cols
        for w in line_words_by_y.get(y, []):
            nearest = min(range(n_cols), key=lambda i: abs(col_anchors[i] - w["x0"]))
            # Pull non-amount tokens that drifted into the amounts zone back
            # into the description column, provided description already has
            # content (so the very first word of a new row isn't misrouted).
            if (nearest >= FIRST_AMT_COL
                    and not _is_amount_token(w["text"])
                    and LAST_TEXT_COL >= 0
                    and cells[LAST_TEXT_COL]):
                nearest = LAST_TEXT_COL
            sep = " " if cells[nearest] else ""
            cells[nearest] += sep + w["text"]
        return [c.strip() for c in cells]

    # ── Step 6: reconstruct header row ──────────────────────────────────────
    header_row = _row_from_y(header_y)

    # Clean up merged header tokens like "(INR)TDS" → "(INR) TDS"
    def _clean_header_cell(text: str) -> str:
        text = re.sub(r"\)([A-Z])", r") \1", text)
        text = re.sub(r"(\d)([A-Z])", r"\1 \2", text)
        return text.strip()

    header_row = [_clean_header_cell(c) for c in header_row]

    # ── Step 7: collect data rows ────────────────────────────────────────────
    y_idx        = sorted_ys.index(header_y)
    data_ys_peek = sorted_ys[y_idx + 1: y_idx + 10]
    _STOP_TRIGGERS = {
        "total", "sub total", "subtotal", "grand total", "net total",
        "gross total", "total invoice amount", "net amount paid",
        "tds deducted", "less tds", "amount in words", "narration",
        "gross invoice total",
    }

    # Average inter-row spacing from rows just below the header
    if len(data_ys_peek) >= 2:
        spacings    = [b - a for a, b in zip(data_ys_peek, data_ys_peek[1:]) if b > a]
        avg_spacing = sum(spacings) / len(spacings) if spacings else 30
    else:
        avg_spacing = 30

    data_rows: list[list[str]] = []
    prev_y = header_y

    for y in sorted_ys[y_idx + 1:]:
        if y - prev_y > avg_spacing * 2.8:
            break

        row_cells = _row_from_y(y)
        row_text  = " ".join(row_cells).strip().lower()

        if not row_text:
            continue

        is_footer = any(row_text.startswith(t) for t in _STOP_TRIGGERS)
        data_rows.append(row_cells)
        if is_footer:
            break

        prev_y = y

    if not data_rows:
        return []

    # ── Step 8: return 2-D table ─────────────────────────────────────────────
    table_2d = [header_row] + data_rows
    print(f"  [borderless-table] detected {len(data_rows)} row(s), "
          f"{n_cols} col(s) — header: {header_row}")
    return table_2d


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

    def _table_grid_from_words(table_obj, words: list[dict]) -> list[list[str]]:
        """
        Rebuild a detected table's cell text by assigning each WHOLE WORD
        (not individual characters) to the single cell whose bounding box
        contains that word's center point.

        pdfplumber's own extract_tables()/Table.extract() builds cell text
        by cropping to each cell's bbox and grabbing whatever CHARACTERS
        overlap that crop rectangle. When a drawn grid line sits even a
        fraction of a point off from where the text is actually rendered —
        routine in generated PDFs, since the lines and the text are usually
        placed independently — a character right at the boundary can land
        in the wrong cell (or get counted towards both). That's what
        produces garbled header text like "description t" (a stray "t"
        bled in from the neighbouring column) or "t amount" (a column
        losing its leading letters to the cell on its left).

        Assigning whole words by their center point is far more robust: for
        a word to land in the wrong cell, its ENTIRE bounding box center
        would have to sit past the boundary, not just a fringe character.

        Cells where no word's center lands inside the bbox at all (e.g. a
        narrow amount column where pdfplumber's own row/column split is a
        touch tighter than the rendered numeral) come back as None here so
        the caller can fall back to native per-cell extraction instead of
        silently losing that value.
        """
        # Small vertical padding: numeric cells in narrow columns are more
        # likely than text cells to have their vertical center sit just
        # outside a tightly-drawn row boundary. A couple of points of slack
        # doesn't risk crossing into the next row/column.
        PAD = 1.5
        grid: list[list[str | None]] = []
        for row in table_obj.rows:
            row_cells: list[str | None] = []
            for cell_bbox in row.cells:
                if cell_bbox is None:
                    row_cells.append(None)
                    continue
                x0, top, x1, bottom = cell_bbox
                cell_words = [
                    w for w in words
                    if x0 - PAD <= (w["x0"] + w["x1"]) / 2 <= x1 + PAD
                    and top - PAD <= (w["top"] + w["bottom"]) / 2 <= bottom + PAD
                ]
                if not cell_words:
                    row_cells.append(None)   # signal: nothing found, fall back
                    continue
                cell_words.sort(key=lambda w: (w["top"], w["x0"]))
                row_cells.append(" ".join(w["text"] for w in cell_words))
            grid.append(row_cells)
        return grid

    def _merge_with_native(word_grid: list[list], native_grid: list[list]) -> list[list[str]]:
        """
        Per-cell hybrid: use the word-centroid reconstruction wherever it
        found something (it fixes the boundary-bleed problem), and fall
        back to pdfplumber's native char-based text for any individual cell
        where word-assignment came up empty (protects against losing real
        values, e.g. a tight numeric/amount column, rather than an
        all-or-nothing table-level fallback).
        """
        merged: list[list[str]] = []
        for r, word_row in enumerate(word_grid):
            native_row = native_grid[r] if r < len(native_grid) else []
            merged_row = []
            for c, cell in enumerate(word_row):
                if cell:
                    merged_row.append(cell)
                else:
                    native_cell = native_row[c] if c < len(native_row) else None
                    merged_row.append(native_cell or "")
            merged.append(merged_row)
        return merged

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:

            # ── Extract words with bounding boxes (used for both KV parsing
            #    and word-based table-cell reconstruction below) ────────────
            words = page.extract_words(
                x_tolerance=5,
                y_tolerance=5,
                keep_blank_chars=False,
                use_text_flow=False,
                extra_attrs=["size"],
            )

            # ── Extract all tables on the page ──────────────────────────────
            table_settings = {
                "vertical_strategy":   "lines_strict",
                "horizontal_strategy": "lines_strict",
            }
            found_tables = page.find_tables(table_settings)
            # Fallback: looser strategy if strict finds nothing
            if not found_tables:
                table_settings = {}
                found_tables = page.find_tables(table_settings)

            page_tables = []
            for tbl_obj in found_tables:
                word_grid = _table_grid_from_words(tbl_obj, words)
                native_grid = tbl_obj.extract()
                page_tables.append(_merge_with_native(word_grid, native_grid))

            for tbl in (page_tables or []):
                clean_tbl = [
                    [_clean(cell) for cell in row]
                    for row in tbl
                    if any(_clean(cell) for cell in row)   # skip blank rows
                ]
                if len(clean_tbl) >= 2:   # at least header + 1 data row
                    tables.append(clean_tbl)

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

            sorted_ys = sorted(lines_by_y)
            line_words_by_y = {
                y: sorted(lines_by_y[y], key=lambda w: w["x0"]) for y in sorted_ys
            }

            # Which y-lines sit entirely inside a drawn table (handled by
            # extract_tables() above, so the KV passes below must skip
            # them) — but ONLY when that table actually has multi-cell
            # rows. Some PDFs draw a border around a label/value block
            # with no INTERNAL gridlines (e.g. a bordered "Payment Advice
            # No | Payment Date | Payment Mode | UTR/Ref No" strip);
            # pdfplumber still reports that as "a table" via find_tables(),
            # but every row collapses to a single full-width cell because
            # there's nothing to split columns on. extract_tables() adds
            # no value in that case, so those lines are left available for
            # the same grid-row / side-by-side passes used outside tables
            # entirely — otherwise a bordered field strip would silently
            # lose its data with no path to recover it.
            table_bboxes = page.find_tables() or []
            multi_col_bboxes = [
                t for t in table_bboxes
                if any(len(row.cells) > 1 for row in t.rows)
            ]
            in_table_y = set()
            for y in sorted_ys:
                lw = line_words_by_y[y]
                for tbl_bbox in multi_col_bboxes:
                    try:
                        tb = tbl_bbox.bbox
                        if (lw[0]["x0"] >= tb[0] - 5 and
                                lw[0]["top"] >= tb[1] - 5 and
                                lw[-1]["x1"] <= tb[2] + 5 and
                                lw[-1]["bottom"] <= tb[3] + 5):
                            in_table_y.add(y)
                            break
                    except Exception:
                        pass

            consumed_y: set = set()

            # ── Borderless-table detection ───────────────────────────────────
            # If no multi-column drawn table was found on this page, run the
            # positional word-geometry detector. It identifies an invoice table
            # that has no drawn lines by finding a header row whose gap-split
            # cells match TABLE_ALIASES / CANONICAL_TABLE_COLUMNS, then assigns
            # every subsequent word to the nearest column anchor. This is the
            # only reliable path for PDFs like borderless.pdf where the table
            # is rendered as visually-aligned plain text with no rules.
            #
            # We guard with drawn_has_multicol so a page that already yielded
            # a proper grid table via extract_tables() is never double-counted.
            drawn_has_multicol = any(
                len(row) > 1
                for tbl in tables
                for row in tbl
            )
            if not drawn_has_multicol:
                borderless_tbl = detect_borderless_table(
                    page               = page,
                    words              = words,
                    already_in_table_y = in_table_y,
                )
                if len(borderless_tbl) >= 2:   # header + at least 1 data row
                    tables.append(borderless_tbl)

            # ── Pre-pass A: label-row -> value-row grid reconstruction ──────
            # Some forms print a row of field labels with NO drawn borders
            # (so extract_tables() misses it entirely), immediately followed
            # by a row of values aligned under each label, e.g.:
            #   Beneficiary Bank   Account Number   IFSC Code   TDS Section
            #   HDFC Bank Ltd.     50200048291766   HDFC0001247 194C
            # This is the SAME shape as a drawn table, just without the
            # lines pdfplumber needs to detect it via extract_tables().
            # Only runs as a fallback for lines extract_tables() didn't
            # already claim, so a real drawn table is never double-counted.
            grid_pairs, consumed_y = _extract_label_value_grid_rows(
                sorted_ys, line_words_by_y, in_table_y, FIELD_GAP_THRESHOLD
            )
            header_pairs.extend(grid_pairs)

            # ── Pre-pass B: side-by-side two-column blocks (FROM / TO) ──────
            # Forms sometimes print two header labels side by side (e.g.
            # "FROM" ... "TO") with a full multi-line address/company block
            # stacked underneath EACH one, in two columns. Splitting by a
            # fixed vertical midline keeps the left block's lines from
            # bleeding into the right block's (and vice versa), so a colon
            # found inside one column (e.g. "GSTIN:") resolves to that
            # column's company only.
            side_pairs, side_consumed = _extract_side_by_side_blocks(
                sorted_ys, line_words_by_y, in_table_y, consumed_y,
                FIELD_GAP_THRESHOLD, page_width,
            )
            header_pairs.extend(side_pairs)
            consumed_y |= side_consumed

            for y in sorted_ys:
                if y in in_table_y or y in consumed_y:
                    continue
                line_words = line_words_by_y[y]

                # A word ending in ":" marks where a label ends and its
                # value begins. A line with no such word at all is never
                # treated as a KV pair — this is what stops a plain title
                # like "PAYMENT ADVICE" from being mistaken for one (the
                # old code's position-based fallback used to fire on it
                # just because the word "ADVICE" sat past a fixed
                # page-width fraction).
                marker_idxs = [i for i, w in enumerate(line_words) if w["text"].endswith(":")]

                if not marker_idxs:
                    # No colon anywhere on the line. Before giving up and
                    # dumping it as an orphan, check whether the line STARTS
                    # with a known label that simply has no trailing colon
                    # in this PDF (e.g. "Vendor   ABC Pvt Ltd" instead of
                    # "Vendor: ABC Pvt Ltd"). We try progressively longer
                    # leading word-spans (1..4 words) against the SAME
                    # alias table used everywhere else (HEADER_ALIASES),
                    # so this works for every canonical field for free —
                    # no per-field special-casing needed. A genuine field
                    # boundary is identified the same way the colon-based
                    # logic identifies one: a horizontal gap >=
                    # FIELD_GAP_THRESHOLD between the label words and the
                    # value words.
                    text = " ".join(w["text"] for w in line_words)
                    matched_no_colon = False
                    max_span = min(4, len(line_words) - 1)
                    # Prefer the LONGEST matching alias span (same reasoning
                    # as the plain-text fallback): "Bank Name" must win over
                    # the shorter "Bank" alias, "Account No" over "Account".
                    best_span = None
                    for span in range(1, max_span + 1):
                        candidate_label = " ".join(
                            w["text"] for w in line_words[:span]
                        ).strip().rstrip(":").strip()
                        norm = _norm_for_alias_lookup(candidate_label)
                        if norm in HEADER_ALIASES:
                            gap = line_words[span]["x0"] - line_words[span - 1]["x1"]
                            if gap >= FIELD_GAP_THRESHOLD:
                                best_span = span
                    if best_span is not None:
                        candidate_label = " ".join(
                            w["text"] for w in line_words[:best_span]
                        ).strip().rstrip(":").strip()
                        value = " ".join(
                            w["text"] for w in line_words[best_span:]
                        ).strip()
                        if candidate_label and value:
                            header_pairs.append((candidate_label, value))
                            matched_no_colon = True
                    if not matched_no_colon and text:
                        orphan_lines.append(text)
                    continue

                # For each marker, walk backward through small gaps to pick
                # up any earlier words that are really part of the SAME
                # label (e.g. "Reference" + "No.:" -> "Reference No.:").
                #
                # We must not let this walk cross into the PREVIOUS field's
                # value — but that value isn't always a single word (e.g.
                # "Vendor Name: Suryavanshi Electricals Pvt. Ltd. Vendor
                # PAN: AATCS8821K" has a 4-word value for "Vendor Name").
                # A pure small-gap walk can't tell "this is still part of
                # my label" from "this is actually the previous field's
                # value, just normally spaced" — both look like small gaps.
                #
                # So the walk only extends backward past a word when doing
                # so still resolves to a KNOWN label in HEADER_ALIASES (the
                # same alias table used everywhere else in this file — no
                # per-field hardcoding). It keeps trying progressively
                # longer spans and remembers the longest one that's a
                # recognised alias; if extending further ever stops being a
                # recognised alias, it does not extend past that point,
                # since the words beyond it almost certainly belong to the
                # previous field's value rather than this label.
                label_starts = []
                for k, m in enumerate(marker_idxs):
                    prev_end = marker_idxs[k - 1] + 1 if k > 0 else 0
                    floor = 0 if k == 0 else prev_end + 1

                    if k == 0:
                        # Nothing precedes this marker on the line, so
                        # there's no previous field's value to accidentally
                        # swallow — the plain small-gap walk is safe here,
                        # exactly as before.
                        ls = m
                        while ls - 1 >= floor:
                            gap = line_words[ls]["x0"] - line_words[ls - 1]["x1"]
                            if gap <= FIELD_GAP_THRESHOLD:
                                ls -= 1
                            else:
                                break
                        label_starts.append(ls)
                        continue

                    best_ls = m  # fallback: label is just the marker word itself
                    ls = m
                    while ls - 1 >= floor:
                        gap = line_words[ls]["x0"] - line_words[ls - 1]["x1"]
                        if gap > FIELD_GAP_THRESHOLD:
                            break
                        candidate_ls = ls - 1
                        candidate_label = " ".join(
                            w["text"] for w in line_words[candidate_ls:m + 1]
                        ).rstrip(":").strip()
                        norm = _norm_for_alias_lookup(candidate_label)
                        ls = candidate_ls
                        if norm in HEADER_ALIASES:
                            best_ls = candidate_ls
                    label_starts.append(best_ls)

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

# _TAB_GAP (minimum whitespace gap that separates a label from its
# right-aligned value in a tab-separated line like "Total       2,00,000")
# is set by apply_config() from config.yaml (parsing.tab_gap)

# Labels that almost always have their value on the NEXT line in plain-text
# payment advices.  Lower-cased for comparison.
# _NEXT_LINE_LABELS is set by apply_config() from config.yaml (matching.next_line_labels)

# Summary-line trigger words (no colon needed) mapped to canonical keys.
# Order matters: more specific phrases first.
# _SUMMARY_LINE_MAP is set by apply_config() from config.yaml (matching.summary_line_map) — order matters, preserved from YAML list order

# Patterns that almost certainly identify a company/vendor name line.
# _COMPANY_RE is set by apply_config() from config.yaml (matching.company_regex), compiled with re.I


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

    # ── Pass 1.5: no-colon KV pairs, label recognised by alias table ────────
    # Same idea as the geometric reader's no-colon fallback: some plain-text
    # PDFs print "Vendor   ABC Pvt Ltd" with no colon at all, just a wide
    # whitespace gap between label and value. We try progressively longer
    # leading word-spans against HEADER_ALIASES (the very same table the
    # colon-based pairs are later classified with), so every existing
    # canonical field is covered automatically — nothing field-specific to
    # maintain here.
    for i, line in enumerate(lines):
        if i in consumed:
            continue
        # Split on a wide gap first; this is what distinguishes a genuine
        # label/value boundary from ordinary word-spacing inside a label.
        parts = re.split(r"\s{2,}", line.strip())
        parts = [p for p in parts if p]
        if len(parts) < 2:
            continue
        words = parts[0].split()
        max_span = min(4, len(words))
        # Prefer the LONGEST matching span so "Bank Name" wins over the
        # shorter "Bank" alias, "Account No" wins over "Account", etc.
        # (HEADER_ALIASES contains entries of differing lengths for the
        # same canonical field, so the longest valid prefix is the most
        # specific — and therefore correct — label.)
        best_span = None
        for span in range(1, max_span + 1):
            candidate_label = " ".join(words[:span]).strip().rstrip(":").strip()
            norm = _norm_for_alias_lookup(candidate_label)
            if norm in HEADER_ALIASES:
                best_span = span
        matched = False
        if best_span is not None:
            candidate_label = " ".join(words[:best_span]).strip().rstrip(":").strip()
            leftover = " ".join(words[best_span:]).strip()
            value = " ".join([leftover] + parts[1:]).strip() if leftover else " ".join(parts[1:]).strip()
            if candidate_label and value:
                header_pairs.append((candidate_label, value))
                consumed.add(i)
                matched = True
        if matched:
            continue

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

# _GENERIC_TITLES is set by apply_config() from config.yaml (matching.generic_titles)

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

# _FOOTER_TRIGGERS is set by apply_config() from config.yaml (matching.footer_triggers)
# _SUMMARY_TRIGGERS is set by apply_config() from config.yaml (matching.summary_triggers)


# Currency markers stripped before parsing — covers common Indian and
# Western prefixes/suffixes so "INR 2,00,000", "Rs. 85,000", "₹50,000.00"
# and "$1,234.56" all end up parsed the same way as a bare number.
# _CURRENCY_TOKENS is set by apply_config() from config.yaml (matching.currency_tokens)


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


# _TRANSACTION_NATURE_ALIASES is set by apply_config() from config.yaml (matching.transaction_nature_aliases)

# Row-label aliases for the transaction-nature layout.
# Maps the normalised text in the label column → the same canonical keys
# used by HEADER_ALIASES / TABLE_ALIASES so the pivot output integrates
# seamlessly with the rest of the pipeline.
# _TN_ROW_ALIASES is set by apply_config() from config.yaml (matching.tn_row_aliases)

# Canonical keys that hold numeric (amount) values in a line item.
# _TN_AMOUNT_KEYS is set by apply_config() from config.yaml (matching.tn_amount_keys)


def _is_transaction_nature_table(table: list[list[str]]) -> bool:
    """
    Return True when the table uses a "Transaction Nature" pivot layout:
    the first column contains row-label strings (e.g. "Invoice Number",
    "TDS", "Net Amount Paid") rather than data values, and the remaining
    columns are the actual per-invoice data.

    Detection heuristics (all must hold):
      1. The first column header matches one of _TRANSACTION_NATURE_ALIASES.
      2. At least half the non-header rows in col-0 map to a known alias in
         _TN_ROW_ALIASES (i.e. they look like field-name labels, not values).
      3. At least one other column contains a numeric amount value.
    """
    if not table or len(table) < 2:
        return False

    # Heuristic 1 — first-column header
    first_col_header = re.sub(r"\s+", " ", _strip_enumerator_prefix(_clean(table[0][0])).lower().strip().rstrip(".:"))
    if first_col_header not in _TRANSACTION_NATURE_ALIASES:
        return False

    # Heuristic 2 — majority of col-0 data cells look like row-label strings
    label_hits = 0
    data_rows = [row for row in table[1:] if any(row)]
    if not data_rows:
        return False

    for row in data_rows:
        if not row:
            continue
        # Strip a leading row enumerator ("A.", "3)", "a ", ...) before
        # matching — structural strip, no-op when absent (see
        # _strip_tn_row_prefix, which covers both punctuated and bare
        # single-letter prefixes for this table type specifically).
        cell_norm = re.sub(r"\s+", " ", _strip_tn_row_prefix(_clean(row[0]))[0].lower().strip().rstrip(".:"))
        # Strip trailing parenthetical annotation e.g. "TDS (u/s 194J)" → "tds"
        cell_norm = re.sub(r"\s*\([^)]*\)\s*$", "", cell_norm).strip()
        if cell_norm in _TN_ROW_ALIASES:
            label_hits += 1

    if label_hits < max(1, len(data_rows) // 2):
        return False

    # Heuristic 3 — at least one other column has a numeric cell
    for row in data_rows:
        for cell in row[1:]:
            if to_float(cell) is not None:
                return True

    return False


_TN_BARE_LETTER_RE = re.compile(r"^\s*([A-Za-z])\s+(?=\S)")


def _strip_tn_row_prefix(text: str) -> tuple[str, str | None]:
    """
    Strip a leading row enumerator from a Transaction-Nature pivot-table row
    label, and — when it's a single letter (a, b, c, ...) — also return
    that letter so repeating per-invoice blocks can be detected later by
    the letter sequence resetting back to 'a' (see
    _group_rows_by_letter_reset).

    Handles two forms:
      punctuated  — "A.", "(b)", "3)", "iii."   (same pattern as the
                    general _ENUM_PREFIX_RE used for header/column
                    matching elsewhere in the pipeline)
      bare letter — "a invoice no", "b tds"      (no punctuation at all —
                    the confirmed real-world format for this table type,
                    which the punctuation-requiring general regex does
                    not cover, since it needs closing punctuation to
                    avoid over-stripping ordinary text)

    This bare-letter form is deliberately scoped to ONLY the Transaction
    Nature pivot-table path (not applied globally via
    _strip_enumerator_prefix) so a genuine header/column label elsewhere
    that happens to start with a single-letter word isn't affected.
    """
    if not text:
        return text, None

    # Punctuated form — reuse the general enumerator regex, but also pull
    # out the letter itself (if it is alphabetic) for grouping purposes.
    if _ENUM_PREFIX_RE.match(text):
        stripped = _ENUM_PREFIX_RE.sub("", text, count=1)
        letter_match = re.match(r"^\s*[\(\[]?([A-Za-z])[\.\)\]]", text)
        letter = letter_match.group(1).lower() if letter_match else None
        return stripped, letter

    # Bare letter form — single alphabetic character, whitespace, more text.
    m = _TN_BARE_LETTER_RE.match(text)
    if m:
        return _TN_BARE_LETTER_RE.sub("", text, count=1), m.group(1).lower()

    return text, None


def _group_rows_by_letter_reset(
    row_idxs: list[int],
    row_letters: dict[int, str | None],
) -> list[list[int]]:
    """
    Split a Transaction-Nature pivot table's data-row indices into one group
    per invoice, using the row-label letter prefix (a, b, c, ...) as the
    boundary marker: a new group starts whenever the letter sequence fails
    to advance past the last letter seen in the current group (most
    commonly, it resets straight back to 'a').

    Rows with no detected letter (e.g. an unrecognised/blank label) are
    appended to whichever group is currently open. If no letters are
    detected at all (the common single-invoice case), everything lands in
    one group — fully backward compatible with documents that don't repeat
    this block.
    """
    groups: list[list[int]] = []
    last_letter: str | None = None
    for idx in row_idxs:
        letter = row_letters.get(idx)
        if letter is not None and last_letter is not None and letter <= last_letter:
            groups.append([])
        if not groups:
            groups.append([])
        groups[-1].append(idx)
        if letter is not None:
            last_letter = letter
    return groups


def pivot_transaction_nature_table(
    table: list[list[str]],
    threshold: float,
) -> tuple[list[dict], dict, dict, dict]:
    """
    Parse a "Transaction Nature" pivot table — one where the first column
    contains row-label strings (Invoice Number, TDS, Net Amount Paid …)
    and each subsequent column is a separate invoice / payment entry.

    The function re-maps rows → columns so that the output matches the
    standard line-item format produced by parse_invoice_table():

        line_items   — list of dicts, one per data column (invoice)
        col_mapping  — {col_index: canonical_key}  (col_index = data col idx)
        table_totals — {} (pivot tables don't usually have footer total rows)

    Row labels are resolved in two stages, exactly like best_match():
      Stage 1 — exact lookup in _TN_ROW_ALIASES  (fast, zero-cost)
      Stage 2 — cosine similarity against CANONICAL_TABLE_COLUMNS  (fallback)

    Unrecognised row labels are added as extra (non-canonical) fields on the
    line-item dict, matching the behaviour of the normal column parser.
    """
    if not table or len(table) < 2:
        return [], {}, {}, {}

    header_row = table[0]
    data_rows  = [row for row in table[1:] if any(row)]

    # Number of data columns = columns in the header beyond the first (label) col
    n_data_cols = len(header_row) - 1
    if n_data_cols < 1:
        return [], {}, {}, {}

    # ── Build row-label → canonical-key mapping ──────────────────────────────
    # Each entry: (row_index_in_data_rows, canonical_key_or_extra_title, raw_label)
    row_label_map: list[tuple[int, str, str]] = []
    # Parallel: row_idx -> detected leading letter ("a", "b", "c", ...) or
    # None. Used below to split repeating per-invoice blocks apart — see
    # _group_rows_by_letter_reset().
    row_letters: dict[int, str | None] = {}

    for row_idx, row in enumerate(data_rows):
        if not row:
            continue
        raw_label = _clean(row[0])
        # match_label is a matching-only working copy with any leading row
        # enumerator stripped — structural, no-op when absent. raw_label
        # itself stays untouched: it's still what gets stored in
        # row_label_map and used for display/extra-column titles below, so
        # PDFs without this prefix pattern see no change.
        #
        # _strip_tn_row_prefix() handles two forms:
        #   punctuated  — "A.", "(b)", "3)", "iii."  (same as the general
        #                 _ENUM_PREFIX_RE used elsewhere in the pipeline)
        #   bare letter — "a invoice no", "b tds"     (no punctuation — the
        #                 confirmed real-world format for this table type,
        #                 which the punctuation-requiring general regex
        #                 does not cover). Scoped to this pivot path only,
        #                 not applied globally, so ordinary header/column
        #                 labels elsewhere can't be affected by a
        #                 coincidental leading single-letter word.
        match_label, row_letter = _strip_tn_row_prefix(raw_label)
        row_letters[row_idx] = row_letter
        norm = re.sub(r"\s+", " ", match_label.lower().strip().rstrip(".:"))
        norm_no_paren = re.sub(r"\s*\([^)]*\)\s*$", "", norm).strip()

        # Stage 1 — exact alias
        canon_key = _TN_ROW_ALIASES.get(norm) or _TN_ROW_ALIASES.get(norm_no_paren)

        # Stage 2 — embedding fallback (best_match also strips the prefix
        # internally, so this is safe either way; passed explicitly here too
        # for clarity/consistency with the Stage 1 lookup above).
        if canon_key is None and match_label:
            matched_key, score = best_match(match_label, CANONICAL_TABLE_COLUMNS, threshold)
            if matched_key:
                canon_key = matched_key

        if canon_key is None and raw_label:
            # Unrecognised — create an extra column with a clean title
            canon_key = title_case_label(raw_label)

        if raw_label:
            row_label_map.append((row_idx, canon_key, raw_label))

    # ── Build line-item dict(s) from the pivot ────────────────────────────────
    #
    # Two layouts are handled:
    #
    # A) Single-invoice, multi-column  (most common — the sample PDF)
    #    e.g. columns = ["Transaction Nature", "Description", "Amount (INR)"]
    #    Each row has its text in col-1 and its amount in col-2.
    #    We produce ONE line-item dict and resolve each field's value by
    #    scanning across all data columns, picking:
    #      • amount keys  → first cell that parses as a number
    #      • text keys    → first non-empty, non-numeric cell
    #
    #    Some documents repeat this whole row-block once per invoice
    #    (e.g. "a invoice no / b tds / c debit-credit", then the letter
    #    sequence resets back to "a" for the next invoice). When that
    #    reset is detected, rows are split into one group per invoice and
    #    one line-item dict is produced per group instead of merging
    #    everything into a single row — see _group_rows_by_letter_reset().
    #
    # B) Multi-invoice  (one data column per invoice)
    #    e.g. columns = ["Transaction Nature", "INV-001", "INV-002", …]
    #    We produce one line-item dict PER data column.
    #    Detected when there are ≥2 data columns AND no data column header
    #    looks like a generic descriptor (e.g. "Description", "Amount").
    #
    # The heuristic: if ANY data-column header matches a known canonical
    # table column (description, amount, etc.) → layout A.
    # Otherwise → layout B.

    _generic_data_headers = {"description", "amount", "amount (inr)", "value",
                             "particulars", "narration", "details", "amt"}
    data_col_headers = [
        re.sub(r"\s+", " ", _clean(header_row[i + 1]).lower().strip().rstrip(".:"))
        for i in range(n_data_cols)
    ]
    is_single_invoice_layout = any(h in _generic_data_headers for h in data_col_headers)

    line_items: list[dict] = []

    if is_single_invoice_layout:
        # Layout A — one invoice (or, if the letter sequence resets, one
        # invoice PER group) — values spread across multiple typed columns.
        row_groups = _group_rows_by_letter_reset(
            [row_idx for row_idx, _canon, _raw in row_label_map], row_letters
        )
        for group_row_idxs in row_groups:
            group_idx_set = set(group_row_idxs)

            # ── Detect a "constant identifier" column for this group ────
            # Some documents carry an identifying number (e.g. a
            # "reference no." column) that repeats unchanged across every
            # row of one invoice's block, rather than living only on a
            # row literally labelled "invoice no". When a data column's
            # value is identical across ≥2 of this group's rows, treat it
            # as that invoice's identifier for invoice_no, and exclude it
            # from the generic per-row scan below so it isn't mistaken
            # for another row's own amount/text value just because it's
            # also non-empty (e.g. that same number outranking the real
            # TDS amount in a left-to-right numeric scan).
            constant_col_idx = None
            constant_col_value = None
            for data_col_idx in range(n_data_cols):
                cell_col = data_col_idx + 1
                seen_vals = set()
                non_empty_count = 0
                for row_idx in group_row_idxs:
                    row = data_rows[row_idx]
                    v = _clean(row[cell_col]) if cell_col < len(row) else ""
                    if v:
                        seen_vals.add(v)
                        non_empty_count += 1
                if len(seen_vals) == 1 and non_empty_count >= 2:
                    constant_col_idx = data_col_idx
                    constant_col_value = next(iter(seen_vals))
                    break

            item: dict = {}
            if constant_col_idx is not None:
                item["invoice_no"] = constant_col_value

            invoice_no_row_idxs: list[int] = []   # tracked for the invoice_amount fallback below

            for row_idx, canon_key, raw_label in row_label_map:
                if row_idx not in group_idx_set:
                    continue
                if canon_key == "invoice_no":
                    invoice_no_row_idxs.append(row_idx)
                    if constant_col_idx is not None:
                        continue   # already resolved via the constant-identifier column above
                row = data_rows[row_idx]
                resolved_val = None

                for data_col_idx in range(n_data_cols):
                    if data_col_idx == constant_col_idx:
                        continue   # this group's identifier column — not this row's own value
                    cell_col = data_col_idx + 1
                    cell_val = _clean(row[cell_col]) if cell_col < len(row) else ""
                    if not cell_val:
                        continue

                    if canon_key in _TN_AMOUNT_KEYS:
                        num = to_float(cell_val)
                        if num is not None:
                            resolved_val = num
                            break
                        if resolved_val is None:
                            resolved_val = cell_val   # fallback — override if numeric found later
                    else:
                        if to_float(cell_val) is None:
                            resolved_val = cell_val
                            break
                        if resolved_val is None:
                            resolved_val = cell_val

                if canon_key in _TN_AMOUNT_KEYS:
                    item[canon_key] = to_float(resolved_val) if isinstance(resolved_val, str) else resolved_val
                else:
                    item[canon_key] = resolved_val if resolved_val else None

            # ── invoice_amount fallback ──────────────────────────────────
            # Some documents never have a row literally labelled "invoice
            # amount" / "gross amount" — the only row for the invoice is
            # the identifier row ("invoice no"), and the actual amount
            # value just sits in THAT row's own amount-typed cell (e.g.
            # "a invoice no | 235689 | 10,000 | invoice amount" — 10,000
            # is the invoice's amount, but no row label ever says so).
            # If invoice_amount is still unset after the scan above, and
            # an invoice_no row exists in this group, pull a numeric value
            # from that row's own remaining (non-identifier) cells.
            if not item.get("invoice_amount"):
                for row_idx in invoice_no_row_idxs:
                    row = data_rows[row_idx]
                    for data_col_idx in range(n_data_cols):
                        if data_col_idx == constant_col_idx:
                            continue
                        cell_col = data_col_idx + 1
                        cell_val = _clean(row[cell_col]) if cell_col < len(row) else ""
                        num = to_float(cell_val) if cell_val else None
                        if num is not None:
                            item["invoice_amount"] = num
                            break
                    if item.get("invoice_amount"):
                        break

            # ── Positional fallback: the "amount" column, by position ────
            # Confirmed rule for this table: within one invoice's group,
            # find the data column literally headed "amount"/"amt" and read
            # off its non-empty values IN ROW ORDER — the first value is
            # that invoice's amount, and if a second value exists, it's the
            # TDS amount. This is a pure positional fallback (independent
            # of row-label matching), for cases where the real row-label
            # wording doesn't match any known alias at all. It only fills
            # in a field that's still missing — it never overrides a value
            # already resolved by the label-matching logic above, and it
            # only applies once an invoice_no has been established for
            # this group.
            if item.get("invoice_no"):
                amount_col_idx = None
                for i, h in enumerate(data_col_headers):
                    if h in ("amount", "amt"):
                        amount_col_idx = i
                        break

                if amount_col_idx is not None:
                    amount_col_values = []
                    for row_idx in group_row_idxs:
                        row = data_rows[row_idx]
                        cell_col = amount_col_idx + 1
                        cell_val = _clean(row[cell_col]) if cell_col < len(row) else ""
                        num = to_float(cell_val) if cell_val else None
                        if num is not None:
                            amount_col_values.append(num)

                    if amount_col_values:
                        if not item.get("invoice_amount"):
                            item["invoice_amount"] = amount_col_values[0]
                        if len(amount_col_values) >= 2 and not item.get("tds_amount"):
                            item["tds_amount"] = amount_col_values[1]

            for mandatory in ("tds_amount", "net_amount"):
                if mandatory not in item:
                    item[mandatory] = None
            # Invoice number is mandatory — see note in Layout B below.
            if item.get("invoice_no"):
                line_items.append(item)

    else:
        # Layout B — each data column is a separate invoice entry
        for data_col_idx in range(n_data_cols):
            item = {}
            for row_idx, canon_key, raw_label in row_label_map:
                row = data_rows[row_idx]
                cell_col = data_col_idx + 1
                cell_val = _clean(row[cell_col]) if cell_col < len(row) else ""
                if canon_key in _TN_AMOUNT_KEYS:
                    item[canon_key] = to_float(cell_val)
                else:
                    item[canon_key] = cell_val if cell_val else None
            for mandatory in ("tds_amount", "net_amount"):
                if mandatory not in item:
                    item[mandatory] = None
            # Invoice number is mandatory — a pivot "invoice column" with
            # no invoice number isn't a traceable line item (e.g. a stray
            # summary column caught by the pivot parser). Drop it instead
            # of letting a NULL invoice_no reach the register.
            if item.get("invoice_no"):
                line_items.append(item)

    # Build col_mapping (one entry per unique canonical key found, in row order)
    col_mapping: dict[int, str] = {}
    header_labels: dict[int, str] = {}
    used_keys: set[str] = set()
    for _row_idx, canon_key, raw_label in row_label_map:
        if canon_key not in used_keys:
            idx = len(col_mapping)
            col_mapping[idx] = canon_key
            header_labels[idx] = raw_label
            used_keys.add(canon_key)

    print(f"  [pivot] Detected Transaction Nature table — "
          f"{n_data_cols} invoice column(s), {len(row_label_map)} row label(s) mapped.")

    return line_items, col_mapping, {}, header_labels


def parse_invoice_table(
    tables: list[list[list[str]]],
    threshold: float,
) -> tuple[list[dict], dict, dict, dict]:
    """
    Find the invoice line-item table among all detected tables.
    Returns:
        line_items      — list of dicts (canonical + extra columns)
        col_mapping     — {col_index: canonical_key or extra_title}
        table_totals    — totals extracted from the table footer rows
        header_labels   — {col_index: original raw header cell text} for the
                           table that was actually chosen/used above. This is
                           returned explicitly (rather than making callers
                           re-derive it from the caller's own `tables` list)
                           because when a page has more than one detected
                           table, the invoice table picked here is not
                           necessarily `tables[0]` — indexing back into
                           `tables[0]` from the caller can point at the wrong
                           table entirely (wrong header, wrong length) and
                           raise IndexError. Returning the exact header cells
                           used here avoids that mismatch.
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
                _, s = best_match(cell, CANONICAL_TABLE_COLUMNS, threshold=TABLE_PICK_THRESHOLD)
                score_sum += s
        if score_sum > best_score_sum:
            best_score_sum = score_sum
            invoice_table  = tbl

    if invoice_table is None:
        return [], {}, {}, {}

    # ── Multi-page / repeated-block merge ───────────────────────────────
    # pdfplumber extracts tables PER PAGE (or per detected grid), so a
    # single logical invoice table that spans N pages — or a
    # Transaction-Nature pivot block that repeats once per invoice — can
    # come back as N separate table objects in `tables`, each starting
    # with the same repeated header row. The scoring loop above picks
    # exactly one of those (ties go to whichever appeared first), silently
    # discarding every other table's rows. Recover them: any other table
    # in `tables` whose header row is identical (after whitespace/case
    # normalisation) to the chosen table's header is a continuation, not a
    # different table — append its data rows (skip its repeated header)
    # onto the chosen table before any further parsing happens. Doing this
    # BEFORE the Transaction-Nature check below means a repeating pivot
    # block is merged into one table first, so the pivot parser's
    # letter-reset grouping (see _group_rows_by_letter_reset) sees every
    # invoice's rows in one place.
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

    # ── Transaction Nature pivot-table detection ──────────────────────────
    # Some payment advices present invoice data as a vertical pivot:
    # the first column is labelled "Transaction Nature" and each of its
    # rows is a field label ("Invoice Number", "TDS", "Net Amount Paid"…).
    # The remaining columns are the per-invoice values — the opposite of
    # the normal orientation. Detect this layout and delegate to the
    # dedicated pivot parser so every field lands in the correct column.
    if _is_transaction_nature_table(invoice_table):
        pv_items, pv_col_mapping, pv_totals, pv_header_labels = \
            pivot_transaction_nature_table(invoice_table, threshold)
        return pv_items, pv_col_mapping, pv_totals, pv_header_labels

    # ── Map each column header → canonical key or extra title ──────────────
    header_row    = invoice_table[0]
    col_mapping   = {}   # col_index → canonical_key or extra_title
    header_labels = {}   # col_index → original raw header cell text
    used_canon    = set()

    for i, cell in enumerate(header_row):
        if not cell:
            continue
        header_labels[i] = cell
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

        # ── Skip rows that are repeated/stray header rows ───────────────────
        # Borderless / plain-text reconstructed tables include the column-
        # header line as row 0, which parse_invoice_table correctly skips
        # via invoice_table[1:].  However multi-page PDFs or looser layouts
        # can produce tables where the header row appears AGAIN inside the
        # data section (e.g. the header is repeated on each page in a
        # borderless table, or the plain-text reconstructor picked it up as
        # a data row because it has the same column count as the data rows).
        #
        # Detect such rows by checking whether every cell in the row matches
        # a known table column header label (via TABLE_ALIASES or
        # col_mapping values) AND none of the cells parse as a number.
        # If both conditions hold, this row IS the header — skip it so it
        # is never counted as an invoice line item.
        numeric_cells = [
            to_float(row[i])
            for i in col_mapping
            if i < len(row) and row[i]
        ]
        has_any_numeric = any(v is not None for v in numeric_cells)

        if not has_any_numeric:
            # All cells are non-numeric — check whether they look like column
            # header labels.  We compare each cell's normalised text against
            # TABLE_ALIASES (exact aliases) or col_mapping values (already-
            # mapped canonical/extra column names).
            mapped_values = {col_mapping[i] for i in col_mapping}
            is_header_row = True
            for i in col_mapping:
                if i >= len(row) or not row[i]:
                    continue
                cell_norm = re.sub(r"\s+", " ", row[i].lower().strip().rstrip(".:"))
                cell_norm_no_paren = re.sub(r"\s*\([^)]*\)\s*$", "", cell_norm).strip()
                # Matches an alias entry OR the mapped canonical/extra name
                # (title-cased or snake_cased form of the column header).
                alias_hit = (
                    cell_norm in TABLE_ALIASES
                    or cell_norm_no_paren in TABLE_ALIASES
                    or cell_norm in mapped_values
                    or cell_norm.replace(" ", "_") in mapped_values
                    or cell_norm.replace("_", " ") in mapped_values
                )
                if not alias_hit:
                    is_header_row = False
                    break
            if is_header_row:
                continue   # skip — this is a header row masquerading as data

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

        # Invoice number is mandatory — a line item with no invoice number
        # isn't a real, traceable invoice line (it's most likely a stray
        # sub-total row, a mis-split description continuation, or noise
        # from table reconstruction). Drop it here rather than letting a
        # NULL invoice_no reach the register / validation stage.
        if not item.get("invoice_no"):
            continue

        line_items.append(item)

    return line_items, col_mapping, table_totals, header_labels


# ─────────────────────────────────────────────────────────────────────────────
# 6.  VALIDATION
# ─────────────────────────────────────────────────────────────────────────────

# TOLERANCE is set by apply_config() from config.yaml (thresholds.validation_tolerance)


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

# HDR_FILL, HDR_FONT, EXTRA_FILL, EXTRA_FONT, NULL_FONT, RED_FILL, GREEN_FILL,
# BODY_FONT are all set by apply_config() from config.yaml (excel.colors /
# excel.font_name / excel.font_size)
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


# FIXED_HEADER_COLS and FIXED_LINE_COLS (ordered canonical output columns)
# are set by apply_config() from config.yaml (excel.columns.header /
# excel.columns.line_items)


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
    detail_ws.title = SHEET_DETAIL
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
                # Fields that are IDENTIFIERS, not quantities — even when
                # every character happens to be a digit (a UTR/reference
                # number, an account number, etc.), they must never be
                # written as an Excel number: that would silently drop
                # leading zeros and risk scientific-notation display for
                # long digit strings. Forced to text explicitly here rather
                # than relying on the value merely happening to already be
                # a Python str (which is fragile against upstream changes).
                is_forced_text = key in ("reference_no",)
                # Auto-detected (extra) columns aren't on the canonical
                # numeric list above since we don't know their meaning
                # ahead of time. For those we let to_float's strict
                # parsing decide on the spot: a genuinely numeric value
                # becomes a float, anything else is written as found.
                try_float = is_numeric or col_type.startswith("extra")

                if val is None:
                    _write_cell(detail_ws, row_num, col_idx, "NULL", font=NULL_FONT)
                elif is_forced_text:
                    _write_cell(detail_ws, row_num, col_idx, str(val),
                                num_fmt="@", font=BODY_FONT)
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
    summary_ws = wb.create_sheet(SHEET_SUMMARY)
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
        REFERENCE_NO_COL = 6  # position of v("reference_no") in row_data above
        summary_ws.row_dimensions[summary_ws.max_row + 1].height = 18
        cur_row = summary_ws.max_row + 1
        for col_idx, val in enumerate(row_data, start=1):
            is_num = col_idx in (8, 9, 10)
            if val == "NULL":
                _write_cell(summary_ws, cur_row, col_idx, "NULL", font=NULL_FONT)
            elif col_idx == REFERENCE_NO_COL:
                # Identifier, not a quantity — force text even if every
                # character happens to be a digit (see detail-sheet comment
                # for why this must not be left to happenstance).
                _write_cell(summary_ws, cur_row, col_idx, str(val), num_fmt="@", font=BODY_FONT)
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
    review_ws = wb.create_sheet(SHEET_REVIEW)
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
    log_ws = wb.create_sheet(SHEET_LOG)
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
    # Only fall back to the orphan-line guess when the header-pair
    # classifier didn't already resolve a payer company. PDFs with an
    # explicit FROM/TO (or Payer/Payee) side-by-side block now have a
    # reliable, correctly-attributed payer_company straight from the
    # header — the orphan-line heuristic exists for PDFs that have no
    # such label at all and is the better source ONLY in that case.
    if not canonical.get("payer_company"):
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
    line_items, col_mapping, table_totals, table_header_labels = parse_invoice_table(raw["tables"], threshold)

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

    # Guarantee net_amount_paid is never left blank, for the same reason as
    # total_invoice_amount/total_tds above: a pivot-style "Transaction
    # Nature" table (like a single-invoice payment advice) usually has no
    # separate footer "Total" row for pivot_transaction_nature_table() to
    # promote from (table_totals stays {}), so net_amount_paid would
    # otherwise sit as NULL even though the line item plainly has it.
    if to_float(canonical.get("net_amount_paid")) is None:
        line_net = [
            li.get("net_amount") for li in line_items
            if li.get("net_amount") is not None
        ]
        if line_net:
            canonical["net_amount_paid"] = sum(line_net)
            print(f"  [net fallback] net_amount_paid computed by summing "
                  f"{len(line_net)} line-item net amount value(s): {canonical['net_amount_paid']}")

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
                "original_label": table_header_labels.get(col_idx, col_name),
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
    # Stage 1: peek at --config only, so that if a non-default config file
    # is requested, its values (e.g. thresholds.similarity_threshold,
    # output.default_filename) become the defaults shown/used below.
    config_parser = argparse.ArgumentParser(add_help=False)
    config_parser.add_argument("--config", default=str(DEFAULT_CONFIG_PATH),
                                help="Path to config.yaml (default: config.yaml "
                                     "next to this script)")
    config_args, _ = config_parser.parse_known_args()
    if Path(config_args.config) != DEFAULT_CONFIG_PATH:
        apply_config(load_config(Path(config_args.config)))

    parser = argparse.ArgumentParser(
        parents=[config_parser],
        description="Payment Advice Register Builder v4 — structural + semantic, no regex/LLM."
    )
    parser.add_argument("--input",     required=True, help="Folder with PDF files")
    parser.add_argument("--output",    default=DEFAULT_OUTPUT_FILENAME)
    parser.add_argument("--threshold", type=float, default=SIMILARITY_THRESHOLD,
                        help="Semantic similarity threshold (default from config.yaml). "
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
