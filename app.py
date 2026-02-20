"""
Streamlit Bill Preparation App

Upload an Excel workbook, select sheets, and generate bills.
"""

import io
import streamlit as st
from bill_preparation import prepare_bills, write_bill_excel
from pdf_generator import generate_pdf_bill

st.set_page_config(page_title="Bill Preparation", page_icon="📄", layout="centered")

st.title("📄 Bill Preparation")
st.caption("Prepare bills from Bills, Specification, and Agreement sheets using ID matching")

# File upload
uploaded = st.file_uploader(
    "Upload Excel file (Bills, Specification, Agreement)",
    type=["xlsx", "xls"],
    help="Workbook must contain Bills (Bill No, Qty, ID), Specification (Specification, ID), Agreement (Rate, ID)",
)

if uploaded:
    # Get sheet names from uploaded file
    import pandas as pd

    try:
        file_bytes = uploaded.read()
        xl = pd.ExcelFile(io.BytesIO(file_bytes), engine="openpyxl")
        sheet_names = xl.sheet_names
    except Exception as e:
        st.error(f"Could not read file: {e}")
        st.stop()

    # Sheet selection
    def idx(name):
        try:
            return sheet_names.index(name)
        except ValueError:
            return 0

    with st.expander("Sheet mapping", expanded=True):
        col1, col2, col3 = st.columns(3)
        with col1:
            bills_sheet = st.selectbox("Bills sheet", sheet_names, index=idx("Bills"))
        with col2:
            spec_sheet = st.selectbox("Specification sheet", sheet_names, index=idx("Specification"))
        with col3:
            agreement_sheet = st.selectbox("Agreement sheet", sheet_names, index=idx("Agreement"))

    if st.button("Prepare Bill", type="primary"):
        with st.spinner("Processing..."):
            try:
                df, groups = prepare_bills(
                    io.BytesIO(file_bytes),
                    output_path=None,
                    bills_sheet=bills_sheet,
                    spec_sheet=spec_sheet,
                    agreement_sheet=agreement_sheet,
                )

                st.success(f"Prepared {len(df)} line items")

                st.dataframe(df, use_container_width=True, hide_index=True)

                # Generate PDF
                pdf_buffer = io.BytesIO()
                generate_pdf_bill(groups, pdf_buffer)
                pdf_bytes = pdf_buffer.getvalue()

                # Download buttons
                col1, col2 = st.columns(2)
                with col1:
                    st.download_button(
                        "📄 Download as PDF",
                        data=pdf_bytes,
                        file_name="prepared_bill.pdf",
                        mime="application/pdf",
                        type="primary",
                    )
                with col2:
                    excel_output = io.BytesIO()
                    write_bill_excel(df, excel_output, sorted_groups=groups)
                    excel_output.seek(0)
                    st.download_button(
                        "📊 Download as Excel",
                        data=excel_output,
                        file_name="prepared_bill.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    )

            except Exception as e:
                st.error(str(e))

else:
    st.info("👆 Upload an Excel file to begin.")
