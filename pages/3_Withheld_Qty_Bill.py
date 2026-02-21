"""Withheld Qty Bill – Qty = Total Qty − Agt Qty from Bills sheet. Same output as Main Bill."""
import io
from pathlib import Path
import streamlit as st
import pandas as pd
from bill_preparation import prepare_bills, write_bill_excel
from pdf_generator import generate_pdf_bill

DEFAULT_DATA_FILE = "BOQ.xlsx"

st.set_page_config(page_title="Withheld Qty Bill | VNBR", page_icon="📑", layout="centered")

st.title("📑 Withheld Qty Bill")
st.caption("Prepare bill using **Withheld Qty** = Total Qty − Agt Qty from the Bills sheet. Output: Sl.No, Agt. No, Quantity, Specification, Rate Unit, Amount.")

uploaded = st.file_uploader(
    "Upload Excel file (Bills, Specification, Agreement)",
    type=["xlsx", "xls"],
    help="Bills sheet must have: Bill No, ID, Total Qty, Agt Qty (or Agt. Qty). Specification and Agreement as in Main Bill. Default: BOQ.xlsx if present.",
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

    if st.button("Prepare Withheld Qty Bill", type="primary"):
        with st.spinner("Processing..."):
            try:
                df, groups = prepare_bills(
                    io.BytesIO(file_bytes),
                    output_path=None,
                    bills_sheet=bills_sheet,
                    spec_sheet=spec_sheet,
                    agreement_sheet=agreement_sheet,
                    use_withheld_qty=True,
                )

                st.success(f"Prepared {len(df)} line items (Qty = Total Qty − Agt Qty)")
                st.dataframe(df, use_container_width=True, hide_index=True)

                pdf_buffer = io.BytesIO()
                generate_pdf_bill(groups, pdf_buffer)
                pdf_bytes = pdf_buffer.getvalue()

                col1, col2 = st.columns(2)
                with col1:
                    st.download_button(
                        "📄 Download as PDF",
                        data=pdf_bytes,
                        file_name="withheld_qty_bill.pdf",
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
                        file_name="withheld_qty_bill.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    )

            except Exception as e:
                st.error(str(e))

else:
    st.info("👆 Upload an Excel file, or place **BOQ.xlsx** in the app directory to use it as default.")
