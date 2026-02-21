"""
Streamlit Bill Preparation V2

Bill No in Arabic number system; select Bill No to prepare.
Output: Sl.No (spec rows only), ID, Total Qty, Since last Qty, Item of work, Rate, Unit, Total Amount, Since last Amount.
"""

import io
from pathlib import Path
import streamlit as st
import pandas as pd
from bill_preparation_v2 import prepare_bills_v2, get_bill_nos
from bill_preparation import write_bill_excel
from pdf_generator_v2 import generate_pdf_bill_v2

DEFAULT_DATA_FILE = "BOQ.xlsx"

st.set_page_config(page_title="Bill Preparation V2", page_icon="📋", layout="centered")

st.title("📋 Bill Preparation V2")
st.caption("Select Bill No (Arabic). Output: Sl.No (spec rows only), ID, Total Qty, Since last Qty, Item of work, Rate, Unit, Total Amount, Since last Amount")

uploaded = st.file_uploader(
    "Upload Excel file (Bills, Specification, Agreement)",
    type=["xlsx", "xls"],
    help="Bills: Bill No (Arabic), Bill Qty, ID. Specification: Specification, ID. Agreement: Rate, Unit, ID. Default: BOQ.xlsx if present.",
)
if uploaded is not None:
    file_bytes = uploaded.read()
    using_default = False
elif Path(DEFAULT_DATA_FILE).exists():
    file_bytes = Path(DEFAULT_DATA_FILE).read_bytes()
    using_default = True
else:
    file_bytes = None
    using_default = False

if file_bytes is not None:
    if using_default:
        st.info(f"Using default data file: **{DEFAULT_DATA_FILE}**")
    try:
        xl = pd.ExcelFile(io.BytesIO(file_bytes), engine="openpyxl")
        sheet_names = xl.sheet_names
    except Exception as e:
        st.error(f"Could not read file: {e}")
        st.stop()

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

    try:
        bill_nos = get_bill_nos(io.BytesIO(file_bytes), bills_sheet=bills_sheet)
    except Exception:
        bill_nos = []
    if not bill_nos:
        st.warning("No Bill Nos found in the Bills sheet. Check the sheet and column name.")
        selected_bill_no = None
    else:
        selected_bill_no = st.selectbox("Select Bill No to prepare", bill_nos, index=0)

    if st.button("Prepare Bill (V2)", type="primary") and selected_bill_no is not None:
        with st.spinner("Processing..."):
            try:
                df, bill_no = prepare_bills_v2(
                    io.BytesIO(file_bytes),
                    selected_bill_no=selected_bill_no,
                    output_path=None,
                    bills_sheet=bills_sheet,
                    spec_sheet=spec_sheet,
                    agreement_sheet=agreement_sheet,
                )

                st.success(f"Prepared Bill No. {bill_no} — {len(df)} rows")

                st.dataframe(df, use_container_width=True, hide_index=True)

                pdf_buffer = io.BytesIO()
                generate_pdf_bill_v2(df, bill_no, pdf_buffer)
                pdf_bytes = pdf_buffer.getvalue()

                col1, col2 = st.columns(2)
                with col1:
                    st.download_button(
                        "📄 Download as PDF",
                        data=pdf_bytes,
                        file_name=f"prepared_bill_v2_{bill_no}.pdf",
                        mime="application/pdf",
                        type="primary",
                    )
                with col2:
                    excel_output = io.BytesIO()
                    write_bill_excel(df, excel_output, bill_no=bill_no)
                    excel_output.seek(0)
                    st.download_button(
                        "📊 Download as Excel",
                        data=excel_output,
                        file_name=f"prepared_bill_v2_{bill_no}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    )

            except Exception as e:
                st.error(str(e))

else:
    st.info("👆 Upload an Excel file, or place **BOQ.xlsx** in the app directory to use it as default.")
