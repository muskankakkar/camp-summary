import io
import numpy as np
import pandas as pd
import streamlit as st
from collections import Counter

# ─────────────────────────────────────────────
# PAGE CONFIG
# ─────────────────────────────────────────────
st.set_page_config(
    page_title="ALIMCO Camp Summary Generator",
    page_icon="📋",
    layout="wide",
)

st.markdown("""
<style>
    .main-header {
        background: linear-gradient(90deg, #4a0080, #7c3aed);
        padding: 20px 30px;
        border-radius: 12px;
        color: white;
        margin-bottom: 24px;
    }
    .report-box {
        border: 2px solid;
        border-radius: 12px;
        padding: 20px;
        margin: 8px 0;
        cursor: pointer;
    }
    .stAlert { border-radius: 10px; }
    .block-container { padding-top: 1.5rem; }
</style>
""", unsafe_allow_html=True)

st.markdown("""
<div class="main-header">
    <h2 style="margin:0">📋 ALIMCO Camp Summary Report Generator</h2>
    <p style="margin:4px 0 0 0; opacity:0.85">
        Artificial Limbs & Manufacturing Corporation of India &nbsp;|&nbsp; Export Division
    </p>
</div>
""", unsafe_allow_html=True)


# ─────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────
def _mode_ignore_nan(series):
    s = series.dropna()
    if s.empty:
        return np.nan
    return Counter(s).most_common(1)[0][0]


def _required_cols_check(df, required):
    missing = [c for c in required if c not in df.columns]
    return missing


def _style_excel(ws, n_venues):
    """Apply basic styling to openpyxl worksheet."""
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    header_fill   = PatternFill("solid", fgColor="4A0080")
    total_fill    = PatternFill("solid", fgColor="D8B4FE")
    nob_fill      = PatternFill("solid", fgColor="FEF3C7")
    white_font    = Font(bold=True, color="FFFFFF")
    bold_font     = Font(bold=True)
    center        = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin          = Side(style="thin")
    border        = Border(left=thin, right=thin, top=thin, bottom=thin)

    max_row = ws.max_row
    max_col = ws.max_column

    for row in ws.iter_rows(min_row=1, max_row=max_row, min_col=1, max_col=max_col):
        for cell in row:
            cell.border = border
            cell.alignment = center

    # Header row
    for cell in ws[1]:
        cell.fill   = header_fill
        cell.font   = white_font

    # Grand Total row (second to last)
    gt_row = max_row - 1
    for cell in ws[gt_row]:
        cell.fill = total_fill
        cell.font = bold_font

    # NOB row (last)
    for cell in ws[max_row]:
        cell.fill = nob_fill
        cell.font = bold_font

    # Auto-width columns
    for col_idx in range(1, max_col + 1):
        col_letter = get_column_letter(col_idx)
        max_len = 0
        for cell in ws[col_letter]:
            try:
                max_len = max(max_len, len(str(cell.value or "")))
            except Exception:
                pass
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 40)


def _to_excel_bytes(dfs_sheets: dict) -> bytes:
    """Write multiple sheets to Excel bytes."""
    import openpyxl
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        for sheet_name, df in dfs_sheets.items():
            df.to_excel(writer, sheet_name=sheet_name[:31], index=False)
            ws = writer.sheets[sheet_name[:31]]
            _style_excel(ws, 0)
    return buf.getvalue()


# ─────────────────────────────────────────────
# ASSESSMENT SUMMARY
# ─────────────────────────────────────────────
def build_assessment_summary(raw: pd.DataFrame, mode: str) -> tuple:
    df = raw.copy()

    REQUIRED = ["Item Name", "Item Id", "Quantity", "Rate",
                "Camp Venue", "Camp ASM From", "Slip No."]
    missing = _required_cols_check(df, REQUIRED)
    if missing:
        return None, None, None, f"Missing columns: {missing}"

    df["Quantity"] = pd.to_numeric(df["Quantity"], errors="coerce").fillna(0)
    df["Rate"]     = pd.to_numeric(df["Rate"],     errors="coerce").fillna(0)
    df["Camp ASM From"] = pd.to_datetime(
        df["Camp ASM From"], errors="coerce"
    ).dt.strftime("%d/%m/%Y")

    if mode == "Venue + Date":
        df["GroupCol"] = df["Camp Venue"].astype(str) + " | " + df["Camp ASM From"].astype(str)
    elif mode == "Venue Only":
        df["GroupCol"] = df["Camp Venue"].astype(str)
    else:
        df["GroupCol"] = df["Camp ASM From"].astype(str)

    pivot_col = "GroupCol"

    long_qty = (
        df[["Item Name", pivot_col, "Quantity"]]
        .rename(columns={"Item Name": "Item", pivot_col: "Venue"})
    )

    qty_pivot = long_qty.pivot_table(
        index="Item", columns="Venue",
        values="Quantity", aggfunc="sum", fill_value=0
    )
    qty_pivot.columns.name = None

    qty_total  = qty_pivot.sum(axis=1).rename("Total Quantity")
    price_map  = df.groupby("Item Name")["Rate"].apply(_mode_ignore_nan)
    item_ids   = df[["Item Name", "Item Id"]].drop_duplicates().set_index("Item Name")

    summary = item_ids.join(qty_pivot, how="right")
    summary.insert(1, "Item Names", summary.index)
    summary.index.name         = None
    summary["Total Quantity"]  = qty_total
    summary["Price"]           = summary["Item Names"].map(price_map)
    summary["Amount"]          = summary["Price"] * summary["Total Quantity"]

    # Grand total row
    gt = {}
    for col in summary.columns:
        if col == "Item Id":       gt[col] = ""
        elif col == "Item Names":  gt[col] = "Grand Total"
        elif pd.api.types.is_numeric_dtype(summary[col]):
            gt[col] = summary[col].sum()
        else:                      gt[col] = ""
    summary = pd.concat([summary, pd.DataFrame([gt])], ignore_index=True)

    # NOB row
    venue_cols = [c for c in summary.columns
                  if c not in ["Item Id","Item Names","Total Quantity","Price","Amount","Sum of NOBs"]]
    nob_row    = {"Item Id": "", "Item Names": "NOB"}
    total_unique = set()
    for venue in venue_cols:
        ids = set(df.loc[df[pivot_col] == venue, "Slip No."].dropna().unique())
        nob_row[venue] = len(ids)
        total_unique.update(ids)
    nob_row.update({"Total Quantity": "", "Price": "", "Amount": ""})
    summary["Sum of NOBs"] = ""
    nob_row["Sum of NOBs"] = len(total_unique)
    summary = pd.concat([summary, pd.DataFrame([nob_row])], ignore_index=True)

    rate_check = (
        df.groupby("Item Name")["Rate"]
        .agg(["count", "nunique", "mean"])
        .reset_index()
    )

    return summary.reset_index(drop=True), long_qty, rate_check, None


# ─────────────────────────────────────────────
# DISTRIBUTION SUMMARY
# ─────────────────────────────────────────────
def build_distribution_summary(raw: pd.DataFrame, mode: str) -> tuple:
    df = raw.copy()

    REQUIRED = ["Item Name", "Item Id", "Quantity", "Rate",
                "Camp Venue", "Reg. DST Date", "Slip No."]
    missing = _required_cols_check(df, REQUIRED)
    if missing:
        return None, None, f"Missing columns: {missing}"

    df["Quantity"]     = pd.to_numeric(df["Quantity"], errors="coerce").fillna(0)
    df["Rate"]         = pd.to_numeric(df["Rate"],     errors="coerce").fillna(0)
    df["Reg. DST Date"] = pd.to_datetime(
        df["Reg. DST Date"], errors="coerce"
    ).dt.strftime("%d/%m/%Y")

    if mode == "Venue + Date":
        df["GroupCol"] = df["Camp Venue"].astype(str) + " | " + df["Reg. DST Date"].astype(str)
    elif mode == "Venue Only":
        df["GroupCol"] = df["Camp Venue"].astype(str)
    else:
        df["GroupCol"] = df["Reg. DST Date"].astype(str)

    pivot_col = "GroupCol"

    long_qty = (
        df[["Item Name", pivot_col, "Quantity"]]
        .rename(columns={"Item Name": "Item", pivot_col: "Venue"})
    )

    qty_pivot = long_qty.pivot_table(
        index="Item", columns="Venue",
        values="Quantity", aggfunc="sum", fill_value=0
    )
    qty_pivot.columns.name = None

    qty_total = qty_pivot.sum(axis=1).rename("Total Quantity")
    price_map = df.groupby("Item Name")["Rate"].apply(_mode_ignore_nan)
    item_ids  = df[["Item Name", "Item Id"]].drop_duplicates().set_index("Item Name")

    summary = item_ids.join(qty_pivot, how="right")
    summary.insert(1, "Item Names", summary.index)
    summary.index.name        = None
    summary["Total Quantity"] = qty_total
    summary["Price"]          = summary["Item Names"].map(price_map)
    summary["Amount"]         = summary["Price"] * summary["Total Quantity"]

    # Grand total row
    gt = {}
    for col in summary.columns:
        if col == "Item Id":       gt[col] = ""
        elif col == "Item Names":  gt[col] = "Grand Total"
        elif pd.api.types.is_numeric_dtype(summary[col]):
            gt[col] = summary[col].sum()
        else:                      gt[col] = ""
    summary = pd.concat([summary, pd.DataFrame([gt])], ignore_index=True)

    # NOB row
    venue_cols   = [c for c in summary.columns
                    if c not in ["Item Id","Item Names","Total Quantity","Price","Amount","Sum of NOBs"]]
    nob_row      = {"Item Id": "", "Item Names": "NOB"}
    total_unique = set()
    for venue in venue_cols:
        ids = set(df.loc[df[pivot_col] == venue, "Slip No."].dropna().unique())
        nob_row[venue] = len(ids)
        total_unique.update(ids)
    nob_row.update({"Total Quantity": "", "Price": "", "Amount": ""})
    summary["Sum of NOBs"] = ""
    nob_row["Sum of NOBs"] = len(total_unique)
    summary = pd.concat([summary, pd.DataFrame([nob_row])], ignore_index=True)

    return summary.reset_index(drop=True), long_qty, None


# ─────────────────────────────────────────────
# SIDEBAR — REPORT TYPE SELECTOR
# ─────────────────────────────────────────────
with st.sidebar:
    st.markdown("### ⚙️ Report Settings")
    report_type = st.radio(
        "**Report Type**",
        ["📊 Assessment Report", "📦 Distribution Report"],
        help="Assessment uses Camp ASM Date. Distribution uses Distribution Date."
    )
    st.divider()
    group_mode = st.radio(
        "**Group By**",
        ["Venue + Date", "Venue Only", "Date Only"],
        help="How to split columns in the pivot table."
    )
    st.divider()
    st.markdown("#### 📌 Required Columns")
    if "Assessment" in report_type:
        st.code("Slip No.\nItem Id\nItem Name\nQuantity\nRate\nCamp Venue\nCamp ASM From", language=None)
    else:
        st.code("Slip No.\nItem Id\nItem Name\nQuantity\nRate\nCamp Venue\nReg. DST Date", language=None)


# ─────────────────────────────────────────────
# MAIN — FILE UPLOAD
# ─────────────────────────────────────────────
is_assessment = "Assessment" in report_type
label = "Assessment" if is_assessment else "Distribution"

col1, col2 = st.columns([2, 1])
with col1:
    st.markdown(f"### {'📊' if is_assessment else '📦'} {label} Report")
    st.caption(
        f"Upload your **{label} Data** Excel file. "
        + ("Uses **Camp ASM From** date and **Camp Venue**." if is_assessment
           else "Uses **Reg. DST Date** and **Camp Venue**.")
    )

uploaded = st.file_uploader(
    f"Upload {label} Data (.xlsx or .csv)",
    type=["xlsx", "xls", "csv"],
    key="uploader"
)

if uploaded is None:
    st.info("👆 Upload your data file to get started.")
    st.stop()

# ─────────────────────────────────────────────
# READ FILE
# ─────────────────────────────────────────────
with st.spinner("Reading file..."):
    try:
        if uploaded.name.endswith(".csv"):
            raw = pd.read_csv(uploaded, skiprows=5)
        else:
            # Files have 5 metadata rows before the actual column headers
            raw = pd.read_excel(uploaded, engine="openpyxl", header=5)
        # Drop unnamed/empty columns
        raw = raw.loc[:, ~raw.columns.str.contains(r'^Unnamed', na=False)]
        raw.columns = raw.columns.str.strip()
        raw = raw.dropna(how='all')          # drop fully empty rows
        raw = raw[raw["Slip No."].notna()]   # keep only real data rows
        raw = raw.reset_index(drop=True)
        # Auto-detect report type from file metadata
        try:
            meta_df = pd.read_excel(uploaded, engine="openpyxl", header=None, nrows=5)
            meta_text = meta_df.to_string()
            if "Non-Distributed" in meta_text or "Status: Non-Distributed" in meta_text:
                st.info("🔍 Auto-detected: **Assessment (Non-Distributed)** file — switch to Assessment Report in sidebar if needed.")
            elif "Distributed" in meta_text:
                st.info("🔍 Auto-detected: **Distributed** file — switch to Distribution Report in sidebar if needed.")
        except Exception:
            pass
        st.caption(f"📂 File: **{uploaded.name}** — detected **{len(raw):,}** data rows after skipping 5 header rows")
        st.success(f"✅ Loaded **{len(raw):,}** rows and **{len(raw.columns)}** columns")
    except Exception as e:
        st.error(f"❌ Could not read file: {e}")
        st.stop()

# Preview
with st.expander("🔍 Preview raw data (first 10 rows)"):
    st.dataframe(raw.head(10).astype(str), width='stretch')
    st.caption(f"Columns found: {list(raw.columns)}")

# ─────────────────────────────────────────────
# GENERATE REPORT
# ─────────────────────────────────────────────
if st.button(f"⚡ Generate {label} Summary", type="primary", width='stretch'):
    with st.spinner("Building summary..."):

        if is_assessment:
            summary, long_qty, rate_check, err = build_assessment_summary(raw, group_mode)
        else:
            summary, long_qty, err = build_distribution_summary(raw, group_mode)
            rate_check = None

    if err:
        st.error(f"❌ Error: {err}")
        st.stop()

    st.success("✅ Summary generated successfully!")
    st.divider()

    # ── KPIs ────────────────────────────────────
    k1, k2, k3, k4 = st.columns(4)
    try:
        gt_row   = summary[summary["Item Names"] == "Grand Total"].iloc[0]
        nob_row  = summary[summary["Item Names"] == "NOB"].iloc[0]
        data_rows= summary[~summary["Item Names"].isin(["Grand Total","NOB"])]
        venue_cols= [c for c in summary.columns
                     if c not in ["Item Id","Item Names","Total Quantity","Price","Amount","Sum of NOBs"]]
        k1.metric("Total Items",    f"{len(data_rows):,}")
        k2.metric("Total Quantity", f"{int(gt_row.get('Total Quantity', 0)):,}")
        k3.metric("Total Amount",   f"₹{float(gt_row.get('Amount', 0)):,.0f}")
        k4.metric("Total NOB",      f"{int(nob_row.get('Sum of NOBs', 0)):,}")
    except Exception:
        pass

    # ── SUMMARY TABLE ────────────────────────────
    st.markdown("#### 📋 Camp Summary Table")
    st.dataframe(summary.astype(str), width='stretch', height=420)

    # ── RATE CHECK (Assessment only) ─────────────
    if rate_check is not None and not rate_check.empty:
        multi_rate = rate_check[rate_check["nunique"] > 1]
        if not multi_rate.empty:
            st.warning(f"⚠️ {len(multi_rate)} item(s) have multiple different rates — check Price column")
            with st.expander("View rate inconsistencies"):
                st.dataframe(multi_rate.astype(str), width='stretch')

    # ── DOWNLOAD ────────────────────────────────
    st.divider()
    st.markdown("#### ⬇️ Download Reports")

    sheets = {"Camp Summary": summary, "Long Format": long_qty}
    if rate_check is not None:
        sheets["Rate Check"] = rate_check

    excel_bytes = _to_excel_bytes(sheets)

    fname = f"{'Assessment' if is_assessment else 'Distribution'}_Camp_Summary_{group_mode.replace(' ','_')}.xlsx"

    dl1, dl2 = st.columns(2)
    with dl1:
        st.download_button(
            label="📥 Download Full Excel Report",
            data=excel_bytes,
            file_name=fname,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width='stretch',
            type="primary",
        )
    with dl2:
        csv_bytes = summary.to_csv(index=False).encode("utf-8")
        st.download_button(
            label="📄 Download Summary as CSV",
            data=csv_bytes,
            file_name=fname.replace(".xlsx", ".csv"),
            mime="text/csv",
            width='stretch',
        )

    # ── VENUE BREAKDOWN ─────────────────────────
    st.divider()
    st.markdown("#### 🏕️ Venue / Date Breakdown")
    venue_cols_disp = [c for c in summary.columns
                       if c not in ["Item Id","Item Names","Total Quantity","Price","Amount","Sum of NOBs"]]
    if venue_cols_disp:
        data_only = summary[~summary["Item Names"].isin(["Grand Total","NOB"])].copy()
        venue_totals = data_only[venue_cols_disp].sum().sort_values(ascending=False).reset_index()
        venue_totals.columns = ["Venue / Date", "Total Quantity"]
        st.dataframe(venue_totals.astype(str), width='stretch', height=280)
