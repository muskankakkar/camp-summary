import streamlit as st
import pandas as pd
import io
from make_camp_summary import build_summary_from_raw

# ---------------------------------------------------
# PAGE CONFIG
# ---------------------------------------------------

st.set_page_config(
    page_title="Camp Summary Dashboard",
    page_icon="📊",
    layout="wide"
)

# ---------------------------------------------------
# HEADER
# ---------------------------------------------------

st.title("📊 Camp Summary Dashboard")

st.markdown("""
Generate automated summaries for:

- ✅ Assessed Data
- ✅ Distributed Data

Upload Excel → Process → Download Final Summary
""")

# ---------------------------------------------------
# SIDEBAR
# ---------------------------------------------------

st.sidebar.header("⚙️ Settings")

data_type = st.sidebar.selectbox(
    "Select Dataset Type",
    [
        "Assessed Data",
        "Distributed Data"
    ]
)

mode = st.sidebar.radio(
    "Summary Format",
    options=[
        "venue_date",
        "venue",
        "date"
    ],
    format_func=lambda x: {
        "venue_date": "📍 Venue + Date",
        "venue": "📍 Venue Only",
        "date": "📅 Date Only"
    }[x]
)

uploaded_file = st.file_uploader(
    "📂 Upload Excel File",
    type=["xlsx"]
)

# ---------------------------------------------------
# DISTRIBUTED DATA FUNCTION
# ---------------------------------------------------

def build_distribution_summary(df, mode="venue_date"):

    df.columns = df.columns.str.strip()

    df["Quantity"] = pd.to_numeric(
        df["Quantity"],
        errors="coerce"
    ).fillna(0)

    if mode == "venue_date":
        group_cols = ["Camp Venue", "Reg. DST Date"]

    elif mode == "venue":
        group_cols = ["Camp Venue"]

    elif mode == "date":
        group_cols = ["Reg. DST Date"]

    else:
        raise ValueError("Invalid mode")

    summary = (
        df.groupby(
            group_cols + ["Item Name"],
            dropna=False
        )["Quantity"]
        .sum()
        .reset_index()
    )

    camp_summary = summary.pivot_table(
        index=group_cols,
        columns="Item Name",
        values="Quantity",
        aggfunc="sum",
        fill_value=0
    ).reset_index()

    long_qty = summary.copy()

    return camp_summary, long_qty

# ---------------------------------------------------
# MAIN PROCESSING
# ---------------------------------------------------

if uploaded_file:

    try:

        raw = pd.read_excel(uploaded_file)

        st.success("✅ File Uploaded Successfully")

        with st.expander("👀 Preview Uploaded Data"):
            st.dataframe(raw.head(20), use_container_width=True)

        with st.spinner("Processing data..."):

            # ----------------------------------------
            # ASSESSED DATA
            # ----------------------------------------

            if data_type == "Assessed Data":

                camp_summary, long_qty, rate_check = (
                    build_summary_from_raw(
                        raw,
                        mode=mode,
                        data_type="NOA"
                    )
                )

            # ----------------------------------------
            # DISTRIBUTED DATA
            # ----------------------------------------

            else:

                camp_summary, long_qty = (
                    build_distribution_summary(
                        raw,
                        mode=mode
                    )
                )

                rate_check = pd.DataFrame()

        # --------------------------------------------
        # METRICS
        # --------------------------------------------

        st.subheader("📈 Summary Statistics")

        col1, col2, col3 = st.columns(3)

        col1.metric(
            "Rows Processed",
            len(raw)
        )

        col2.metric(
            "Unique Items",
            long_qty["Item Name"].nunique()
            if "Item Name" in long_qty.columns
            else long_qty["Item"].nunique()
        )

        col3.metric(
            "Total Quantity",
            int(long_qty["Quantity"].sum())
        )

        # --------------------------------------------
        # CAMP SUMMARY
        # --------------------------------------------

        st.subheader("📋 Camp Summary")

        st.dataframe(
            camp_summary,
            use_container_width=True
        )

        # --------------------------------------------
        # LONG FORMAT
        # --------------------------------------------

        with st.expander("🔍 Long Format Data"):
            st.dataframe(
                long_qty,
                use_container_width=True
            )

        # --------------------------------------------
        # RATE CHECK
        # --------------------------------------------

        if not rate_check.empty:

            with st.expander("💰 Rate Check"):
                st.dataframe(
                    rate_check,
                    use_container_width=True
                )

        # --------------------------------------------
        # EXPORT
        # --------------------------------------------

        output = io.BytesIO()

        with pd.ExcelWriter(
            output,
            engine="xlsxwriter"
        ) as writer:

            camp_summary.to_excel(
                writer,
                sheet_name="Camp Summary",
                index=False
            )

            long_qty.to_excel(
                writer,
                sheet_name="Long Format",
                index=False
            )

            if not rate_check.empty:

                rate_check.to_excel(
                    writer,
                    sheet_name="Rate Check",
                    index=False
                )

        output.seek(0)

        st.download_button(
            label="⬇️ Download Final Excel",
            data=output,
            file_name="camp_summary.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    except Exception as e:

        st.error(f"❌ Error: {str(e)}")

# ---------------------------------------------------
# FOOTER
# ---------------------------------------------------

st.markdown("---")

st.caption(
    "Developed for automated camp summary generation"
)