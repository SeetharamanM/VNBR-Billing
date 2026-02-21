"""
VNBR Bill Preparation – Streamlit app entry point.
Use the sidebar to open Main Bill (all bills) or V2 Bill (select one Bill No).
"""

import streamlit as st

st.set_page_config(
    page_title="VNBR Bill Preparation",
    page_icon="📋",
    layout="centered",
    initial_sidebar_state="expanded",
)

st.title("📋 VNBR Bill Preparation")
st.markdown("Prepare bills from an Excel workbook (Bills, Specification, Agreement sheets).")

st.markdown("---")
st.subheader("Choose a mode")

st.markdown("""
- **Main Bill** – Prepare all bills in one go. Output: Sl.No, Agt. No, Quantity, Specification, Rate Unit, Amount.
- **V2 Bill** – Select one Bill No. Output: specification rows (Sl.No + Agt. No. + spec) and item rows (Agt. No., Total Qty, Since last Qty, Item of work from Agreement Estimate, Rate, Unit, Total Amount, Since last Amount).
- **Withheld Qty Bill** – Same layout as Main Bill; **Qty** = Total Qty − Agt Qty from the Bills sheet.
""")

st.info("👈 Use the **sidebar** to open **Main Bill**, **V2 Bill**, or **Withheld Qty Bill**.")
