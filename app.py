"""
Payment Advice Register Builder — Streamlit UI
================================================
A browser front-end around build_register_v22.py. It doesn't reimplement any
extraction/matching logic — it imports the script as a module and calls its
existing functions (process_pdf, build_excel, apply_config) directly, so the
UI and the CLI always behave identically.

SETUP (one-time, on your local machine)
    pip install -r requirements.txt

RUN
    streamlit run app.py

    Runs locally in your browser (usually http://localhost:8501). Nothing is
    uploaded anywhere else — PDFs are processed in a temp folder on your own
    machine and discarded when the app closes.
"""

import copy
import tempfile
from pathlib import Path

import streamlit as st
import yaml

import build_register_v24 as core


# ─────────────────────────────────────────────────────────────────────────────
# Helpers
# ─────────────────────────────────────────────────────────────────────────────

def merge_config(base: dict, override: dict) -> dict:
    """Shallow-merge one level deep so an uploaded config that only sets e.g.
    'thresholds' doesn't wipe out the default 'matching' tables."""
    merged = copy.deepcopy(base)
    for key, val in (override or {}).items():
        if isinstance(val, dict) and isinstance(merged.get(key), dict):
            merged[key].update(val)
        else:
            merged[key] = val
    return merged


def summary_rows(records: list[dict]) -> list[dict]:
    rows = []
    for r in records:
        c = r["canonical"]
        rows.append({
            "File":        r["source_file"],
            "Payer":       c.get("payer_company") or "NULL",
            "Vendor":      c.get("vendor_name") or "NULL",
            "Net Paid":    c.get("net_amount_paid") if c.get("net_amount_paid") is not None else "NULL",
            "Line Items":  len(r.get("line_items", [])),
            "New Columns": len(r.get("new_col_log", [])),
            "Issues":      len(r.get("issues", [])),
        })
    return rows


# ─────────────────────────────────────────────────────────────────────────────
# Page setup
# ─────────────────────────────────────────────────────────────────────────────

st.set_page_config(page_title="Payment Advice Register Builder", layout="wide")
st.title("📋 Payment Advice Register Builder")
st.caption(
    "Turns a folder of payment-advice PDFs into one Excel register — "
    "positional + semantic field matching, no regex/LLM extraction."
)

if "records" not in st.session_state:
    st.session_state.records = None
    st.session_state.output_bytes = None
    st.session_state.output_name = None


# ─────────────────────────────────────────────────────────────────────────────
# Sidebar — configuration
# ─────────────────────────────────────────────────────────────────────────────

st.sidebar.header("⚙️ Settings")

uploaded_config = st.sidebar.file_uploader(
    "Custom config.yaml (optional)", type=["yaml", "yml"],
    help="Overrides the bundled config.yaml. Any section you leave out keeps "
         "its default value (e.g. uploading just 'thresholds' won't wipe out "
         "the matching tables).",
)

if uploaded_config is not None:
    try:
        override_cfg = yaml.safe_load(uploaded_config.getvalue().decode("utf-8")) or {}
        base_cfg = merge_config(core.CONFIG, override_cfg)
        st.sidebar.success("Custom config loaded.")
    except yaml.YAMLError as exc:
        st.sidebar.error(f"Couldn't parse that YAML: {exc}")
        base_cfg = copy.deepcopy(core.CONFIG)
else:
    base_cfg = copy.deepcopy(core.CONFIG)

base_cfg.setdefault("thresholds", {})
base_cfg.setdefault("output", {})

similarity_threshold = st.sidebar.slider(
    "Similarity threshold", 0.0, 1.0,
    float(base_cfg["thresholds"].get("similarity_threshold", 0.50)), 0.01,
    help="Below this, a label doesn't match any canonical field well enough "
         "and becomes a new auto-generated column instead of NULL. Lower = "
         "more lenient matching.",
)
table_pick_threshold = st.sidebar.slider(
    "Table-pick threshold", 0.0, 1.0,
    float(base_cfg["thresholds"].get("table_pick_threshold", 0.30)), 0.01,
    help="Used only to decide which table on the page is the invoice table.",
)
validation_tolerance = st.sidebar.number_input(
    "Validation tolerance", min_value=0.0,
    value=float(base_cfg["thresholds"].get("validation_tolerance", 1.0)), step=0.5,
    help="Max allowed difference between summed line items and document "
         "totals before it's flagged in 'Needs Review'.",
)
output_filename = st.sidebar.text_input(
    "Output filename",
    value=base_cfg["output"].get("default_filename", "payment_register.xlsx"),
)

base_cfg["thresholds"]["similarity_threshold"] = similarity_threshold
base_cfg["thresholds"]["table_pick_threshold"] = table_pick_threshold
base_cfg["thresholds"]["validation_tolerance"] = validation_tolerance
base_cfg["output"]["default_filename"] = output_filename

with st.sidebar.expander("Advanced: view / edit full config.yaml"):
    cfg_text = st.text_area(
        "config.yaml", value=yaml.dump(base_cfg, sort_keys=False, allow_unicode=True),
        height=300,
    )
    if st.button("Apply edited YAML"):
        try:
            base_cfg = yaml.safe_load(cfg_text) or {}
            st.success("Applied — will be used on the next run.")
        except yaml.YAMLError as exc:
            st.error(f"YAML error: {exc}")

core.apply_config(base_cfg)


# ─────────────────────────────────────────────────────────────────────────────
# Main — upload & run
# ─────────────────────────────────────────────────────────────────────────────

uploaded_pdfs = st.file_uploader(
    "Upload payment advice PDFs", type=["pdf"], accept_multiple_files=True,
)

run = st.button("🚀 Build Register", type="primary", disabled=not uploaded_pdfs)

if run and uploaded_pdfs:
    with tempfile.TemporaryDirectory() as tmp_dir:
        tmp_path = Path(tmp_dir)
        pdf_paths = []
        for f in uploaded_pdfs:
            p = tmp_path / f.name
            p.write_bytes(f.getvalue())
            pdf_paths.append(p)

        records = []
        logs = []
        progress = st.progress(0.0, text="Starting…")

        for i, pdf_path in enumerate(pdf_paths):
            progress.progress(i / len(pdf_paths), text=f"Processing {pdf_path.name}…")
            try:
                rec = core.process_pdf(pdf_path, similarity_threshold)
                records.append(rec)
                status = "OK" if not rec["issues"] else f"{len(rec['issues'])} issue(s)"
                logs.append(f"✅ {pdf_path.name} — {status}")
            except Exception as exc:
                logs.append(f"❌ {pdf_path.name} — FAILED: {exc}")
        progress.progress(1.0, text="Done.")

        with st.expander("Processing log", expanded=False):
            st.code("\n".join(logs) or "Nothing processed.")

        if records:
            out_path = tmp_path / (output_filename or "payment_register.xlsx")
            core.build_excel(records, out_path)
            st.session_state.records = records
            st.session_state.output_bytes = out_path.read_bytes()
            st.session_state.output_name = out_path.name
        else:
            st.session_state.records = None
            st.error("No records were extracted from any PDF — check the log above.")


# ─────────────────────────────────────────────────────────────────────────────
# Results
# ─────────────────────────────────────────────────────────────────────────────

if st.session_state.records:
    records = st.session_state.records

    st.subheader("Summary")
    st.dataframe(summary_rows(records), use_container_width=True)

    total_issues = sum(len(r.get("issues", [])) for r in records)
    total_new_cols = sum(len(r.get("new_col_log", [])) for r in records)
    c1, c2, c3 = st.columns(3)
    c1.metric("Records", len(records))
    c2.metric("Validation issues", total_issues)
    c3.metric("New columns created", total_new_cols)

    if total_issues:
        st.warning(f"{total_issues} validation issue(s) — see the 'Needs Review' sheet.")
    else:
        st.success("All records validated cleanly.")

    st.download_button(
        "⬇️ Download Excel register",
        data=st.session_state.output_bytes,
        file_name=st.session_state.output_name,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )
