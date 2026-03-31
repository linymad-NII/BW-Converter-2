"""
SAP Revenue Report Reformatter — Streamlit App
Run with:  streamlit run sap_reformatter_app.py
"""

import io
import math
import re
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="SAP Revenue Reformatter",
    page_icon="📊",
    layout="centered",
)

st.markdown("""
<style>
    .block-container { padding-top: 2rem; }
    [data-testid="stFileUploader"] {
        border: 2px dashed #d0d5dd;
        border-radius: 10px;
        padding: 1rem;
        background: #f9fafb;
    }
    .result-box {
        background: #f0fdf4;
        border: 1px solid #86efac;
        border-radius: 8px;
        padding: 1rem 1.25rem;
        margin-top: 0.75rem;
    }
    .stat-row {
        display: flex;
        gap: 2rem;
        flex-wrap: wrap;
        margin-top: 0.5rem;
    }
    .stat-item { text-align: center; }
    .stat-num {
        font-size: 1.6rem;
        font-weight: 700;
        color: #15803d;
        line-height: 1.1;
    }
    .stat-label {
        font-size: 0.78rem;
        color: #6b7280;
        text-transform: uppercase;
        letter-spacing: 0.04em;
    }
</style>
""", unsafe_allow_html=True)

OUTPUT_COLUMNS = [
    "Sales Order Number", "Item Code", "Description",
    "Sales Rep", "Sales Region", "Customer",
    "Postal Code", "Units", "Value",
]
PLACEHOLDER_DESCRIPTION = "Customers"
TOTAL_ROW_MARKER        = "Overall Result"


def find_header_row(df):
    """
    Find the real column header row by looking for a row that contains
    Sales Order Number, Material, Units, and Dealer Net all together.
    This avoids false positives from the SAP filter/metadata section.
    """
    REQUIRED = {"Sales Order Number", "Material", "Units", "Dealer Net"}
    for i in range(len(df)):
        row_vals = {str(v).strip() for v in df.iloc[i] if not pd.isna(v)}
        if len(REQUIRED & row_vals) >= 3:
            return i
    raise ValueError(
        "Could not find the data column header row in this file.  \n"
        "Please make sure you're uploading the raw SAP BEx export (.xls)."
    )


def map_columns(header_series):
    """
    Build output_column -> raw_col_index by reading the actual SAP header names.
    Handles any column ordering. Sales Region is optional (not in all exports).
    """
    labels = list(header_series)
    n = len(labels)
    cols = {}

    for i, label in enumerate(labels):
        if pd.isna(label):
            continue
        s = str(label).strip()
        nxt_is_nan = (i + 1 < n) and pd.isna(labels[i + 1])

        if s == "Sales Order Number":
            cols["Sales Order Number"] = i
        elif s == "Material":
            cols["Item Code"] = i
            if nxt_is_nan:
                cols["Description"] = i + 1
        elif s == "Sales Rep (Ship to)":
            cols["Sales Rep"] = (i + 1) if nxt_is_nan else i
        elif s == "Sales Office (Ship to)":
            cols["Sales Region"] = (i + 1) if nxt_is_nan else i
        elif s == "Ship-to Party":
            cols["Customer"] = (i + 1) if nxt_is_nan else i
        elif s == "Postal Code":
            cols["Postal Code"] = i
        elif s == "Units":
            cols["Units"] = i
        elif s == "Dealer Net":
            cols["Value"] = i

    return cols


def round_half_away(x):
    if pd.isna(x):
        return pd.NA
    f = float(x)
    return int(math.copysign(math.floor(abs(f) + 0.5), f))


def reformat_bytes(file_bytes, filename):
    """Process raw file bytes; return (output_bytes, stats_dict)."""
    buf = io.BytesIO(file_bytes)

    try:
        df_raw = pd.read_excel(buf, sheet_name="Sheet1", header=None)
    except Exception:
        raise ValueError(
            "Could not read a sheet named **Sheet1** from this file.  \n"
            "Please upload the original raw SAP export — not a previously reformatted file."
        )

    header_row = find_header_row(df_raw)
    col_map = map_columns(df_raw.iloc[header_row])

    required = [c for c in OUTPUT_COLUMNS if c != "Sales Region"]
    missing = [c for c in required if c not in col_map]
    if missing:
        raise ValueError(
            f"Could not find required columns: **{', '.join(missing)}**.  \n"
            "Please check that this is a valid SAP BEx revenue export."
        )

    data = df_raw.iloc[header_row + 1:].copy().reset_index(drop=True)
    raw_count = len(data)

    # Remove grand-total row
    mask_total = data.iloc[:, 0].astype(str).str.strip() == TOTAL_ROW_MARKER
    data = data[~mask_total].reset_index(drop=True)

    # Remove placeholder rows
    desc_col = col_map.get("Description")
    removed_count = 0
    if desc_col is not None:
        mask_ph = data.iloc[:, desc_col] == PLACEHOLDER_DESCRIPTION
        removed_count = int(mask_ph.sum()) + int(mask_total.sum())
        data = data[~mask_ph].reset_index(drop=True)

    # Forward-fill dimension columns
    numeric_cols = {"Units", "Value"}
    for col_name, col_idx in col_map.items():
        if col_name not in numeric_cols:
            data.iloc[:, col_idx] = data.iloc[:, col_idx].replace("", pd.NA).ffill()

    # Normalize postal codes
    pc_idx = col_map["Postal Code"]
    data.iloc[:, pc_idx] = data.iloc[:, pc_idx].astype(str).map(
        lambda x: ("0" + x) if (re.fullmatch(r"\d{4}", x) and x.startswith("0")) else x
    )

    # Build output
    output = pd.DataFrame()
    for col_name in OUTPUT_COLUMNS:
        if col_name in col_map:
            output[col_name] = data.iloc[:, col_map[col_name]].values
        else:
            output[col_name] = ""

    output["Value"] = (
        pd.to_numeric(output["Value"], errors="coerce")
        .map(round_half_away)
        .astype("Int64")
    )
    output["Units"] = pd.to_numeric(output["Units"], errors="coerce").astype("Int64")

    out_buf = io.BytesIO()
    with pd.ExcelWriter(out_buf, engine="openpyxl") as writer:
        output.to_excel(writer, sheet_name="Copy of Revenue Units & Dollars", index=False)
    out_buf.seek(0)

    stats = {
        "rows":         len(output),
        "orders":       output["Sales Order Number"].nunique(),
        "total_value":  pd.to_numeric(output["Value"], errors="coerce").sum(),
        "removed_rows": removed_count,
    }
    return out_buf.getvalue(), stats


# ── UI ────────────────────────────────────────────────────────────────────────

st.title("📊 SAP Revenue Reformatter")
st.markdown(
    "Upload the raw SAP BEx export and get back a clean, analysis-ready Excel file — "
    "no manual cleanup needed."
)
st.divider()

uploaded = st.file_uploader(
    "Drop your raw SAP export here",
    type=["xls", "xlsx"],
    help="This should be the file that comes directly out of SAP — the one with "
         "all the messy header rows at the top.",
)

if uploaded is not None:
    file_bytes = uploaded.read()
    stem = uploaded.name.rsplit(".", 1)[0]
    output_filename = stem + "_reformatted.xlsx"

    with st.spinner("Processing…"):
        try:
            out_bytes, stats = reformat_bytes(file_bytes, uploaded.name)
            success = True
        except ValueError as e:
            st.error(str(e))
            success = False
        except Exception as e:
            st.error(f"Unexpected error: {e}")
            success = False

    if success:
        st.success("✅ File reformatted successfully!")

        st.markdown(f"""
        <div class="result-box">
          <div class="stat-row">
            <div class="stat-item">
              <div class="stat-num">{stats['rows']:,}</div>
              <div class="stat-label">Line items</div>
            </div>
            <div class="stat-item">
              <div class="stat-num">{stats['orders']:,}</div>
              <div class="stat-label">Sales orders</div>
            </div>
            <div class="stat-item">
              <div class="stat-num">${stats['total_value']:,.0f}</div>
              <div class="stat-label">Total value</div>
            </div>
            <div class="stat-item">
              <div class="stat-num">{stats['removed_rows']:,}</div>
              <div class="stat-label">Junk rows removed</div>
            </div>
          </div>
        </div>
        """, unsafe_allow_html=True)

        st.write("")

        st.download_button(
            label="⬇️  Download reformatted file",
            data=out_bytes,
            file_name=output_filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            type="primary",
        )

        with st.expander("👀 Preview first 20 rows"):
            preview_df = pd.read_excel(io.BytesIO(out_bytes), sheet_name=0, nrows=20)
            st.dataframe(preview_df, use_container_width=True, hide_index=True)

st.divider()

with st.expander("ℹ️  What does this tool do?"):
    st.markdown("""
**This tool cleans up the raw SAP BEx revenue export into a tidy spreadsheet.**

The raw SAP file has ~38 rows of metadata at the top, paired code-and-description columns,
placeholder rows, and a grand-total row — none of which you need.
This tool removes all of that automatically and produces a clean 9-column file.

It also handles different SAP export layouts automatically — the column order
SAP uses can vary between exports, and the tool detects the right columns by name.

| Output column | Source |
|---|---|
| Sales Order Number | As-is from SAP |
| Item Code | "Material" field |
| Description | Material description text |
| Sales Rep | Sales rep name (drops numeric code) |
| Sales Region | Sales office description (blank if not in export) |
| Customer | Customer name (drops SAP customer code) |
| Postal Code | Preserved as text (leading zeros kept) |
| Units | As-is |
| Value | Dealer Net, rounded to whole dollars |

**What gets removed:**
- The ~38-row SAP metadata header
- "Customers" placeholder rows (housekeeping rows with no real transaction)
- The "Overall Result" grand-total row at the bottom

**File format:** Upload `.xls` or `.xlsx` · Output is always `.xlsx`
""")
