"""
app.py
------
Streamlit front-end for the Clean Pricing Generator.

Run locally:
    streamlit run app.py

Deploy:
    Push to GitHub → connect repo on share.streamlit.io
"""

import streamlit as st
import pandas as pd
from processor import process_file, rows_to_csv, OUTPUT_COLUMNS

# ---------------------------------------------------------------------------
# Page config
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title="Clean Pricing Generator",
    page_icon="💰",
    layout="wide",
)

# ---------------------------------------------------------------------------
# Header
# ---------------------------------------------------------------------------
st.title("💰 Clean Pricing Generator")
st.markdown(
    "Upload a **ROOT pricing Excel file** to automatically generate the "
    "**Clean Pricing CSV** — ready to import."
)
st.divider()

# ---------------------------------------------------------------------------
# File upload
# ---------------------------------------------------------------------------
uploaded_file = st.file_uploader(
    "📂 Upload ROOT Excel file (.xlsx)",
    type=["xlsx"],
    help="The file can contain multiple sheets (US, CA, AU, EU) and multiple "
         "product tables per sheet.",
)

# ---------------------------------------------------------------------------
# Processing
# ---------------------------------------------------------------------------
if uploaded_file is not None:
    file_bytes = uploaded_file.read()

    with st.spinner("Processing file…"):
        try:
            all_rows, skipped_sheets, stats = process_file(file_bytes)
        except Exception as e:
            st.error(f"❌ An error occurred while processing the file:\n\n`{e}`")
            st.stop()

    # ── Summary ─────────────────────────────────────────────────────────────
    st.subheader("📊 Processing Summary")

    col1, col2, col3, col4 = st.columns(4)
    col1.metric("Sheets Processed",  len(stats["processed_sheets"]))
    col2.metric("Tables Found",      stats["total_tables"])
    col3.metric("SKUs Processed",    stats["total_skus"])
    col4.metric("Output Rows",       stats["total_output_rows"])

    if stats["processed_sheets"]:
        st.success(
            f"✅ Processed sheets: **{', '.join(stats['processed_sheets'])}**"
        )

    if skipped_sheets:
        st.info(
            f"ℹ️ Skipped sheets (non-standard structure): "
            f"**{', '.join(skipped_sheets)}**"
        )

    if stats["total_skus"] == 0:
        st.warning(
            "⚠️ No SKU data rows were found. Please check the uploaded file."
        )
        st.stop()

    st.divider()

    # ── Preview ──────────────────────────────────────────────────────────────
    st.subheader("🔍 Output Preview")

    # Build a preview DataFrame (skip None separator rows)
    data_rows  = [r for r in all_rows if r is not None]
    df_preview = pd.DataFrame(data_rows, columns=OUTPUT_COLUMNS)

    st.markdown(
        f"Showing all **{len(df_preview)}** data rows "
        f"(empty separator rows between tables are included in the CSV download)."
    )
    st.dataframe(
        df_preview,
        use_container_width=True,
        hide_index=True,
    )

    st.divider()

    # ── Download ─────────────────────────────────────────────────────────────
    st.subheader("⬇️ Download")

    csv_bytes = rows_to_csv(all_rows)

    # Suggest a filename based on the uploaded file
    base_name = uploaded_file.name.rsplit(".", 1)[0]
    output_filename = f"CLEAN_PRICING_{base_name}.csv"

    st.download_button(
        label="⬇️ Download Clean Pricing CSV",
        data=csv_bytes,
        file_name=output_filename,
        mime="text/csv",
        type="primary",
    )

    st.caption(
        "💡 **Note:** Item-Code and Country-Code can be filled in manually "
        "after downloading. Country-Code is auto-detected from the sheet name "
        "(US → USA, CA → CAN, AU → AUS, EU → EUR)."
    )

# ---------------------------------------------------------------------------
# Footer (shown when no file is uploaded)
# ---------------------------------------------------------------------------
else:
    st.info(
        "👆 Upload a ROOT pricing Excel file above to get started.\n\n"
        "**Supported country sheets:** US, CA, AU, EU  \n"
        "**Output:** One CSV with two rows per SKU — "
        "Price-Level 1 (MP) and Price-Level 3 (VIP)."
    )
