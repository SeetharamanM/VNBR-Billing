# VNBR Bill Preparation

Prepares bills from an Excel workbook by joining data from the **Bills**, **Specification**, and **Agreement** sheets. Two flows are supported: **main** (all bills, single layout) and **V2** (select one Bill No, layout with specification rows and item rows).

## Excel structure

### Bills
- **Bill No** – Bill identifier (e.g. Arabic numerals)
- **Bill Qty** (or **Qty**) – Quantity
- **ID** – Link to Specification (integer part) and Agreement (full ID)

### Specification
- **Specification** – Description used as the specification header per integer ID
- **ID** – Link key (integer part used for matching)

### Agreement
- **ID** – Link key (full ID, e.g. 1.1, 1.2)
- **Rate** – Unit rate
- **Unit** – Unit of measure
- **Estimate** – Item-of-work description (used in V2 for item rows)
- **Agt. No** – Optional agreement number

---

## Main bill preparation

Produces one output per bill with columns: Sl.No, Agt. No, Quantity, Specification, Rate Unit, Amount. Specification and item rows are grouped by integer part of ID.

### Output columns (main)

| Sl.No | Agt. No | Quantity | Specification | Rate Unit | Amount |
|-------|---------|----------|----------------|-----------|--------|
| 1     | ...     | ...      | ...            | ...       | Qty×Rate |

### Usage (main)

```bash
# Use default BOQ.xlsx
python bill_preparation.py

# Custom input/output
python bill_preparation.py BOQ.xlsx -o output_bill.xlsx

# Custom sheet names
python bill_preparation.py BOQ.xlsx --bills-sheet Bills --spec-sheet Specification --agreement-sheet Agreement
```

Streamlit (local): `streamlit run streamlit_app.py` (home + **Main Bill** and **V2 Bill** in sidebar), or `streamlit run app.py` / `streamlit run app_bill_v2.py` for a single flow.

---

## Bill preparation V2

Select a single **Bill No** from the Bills sheet. Output is grouped by integer ID: one **specification row** (integer ID + specification text), then **item rows** (full ID, quantities, item of work from Agreement **Estimate**, rate, unit, amounts). Sl.No is shown only on specification rows.

### Output columns (V2)

| Sl.No | Agt. No. | Total Qty | Since last Qty | Item of work | Rate | Unit | Total Amount | Since last Amount |
|-------|----------|----------|----------------|--------------|------|------|--------------|-------------------|

- **Specification row** (one per integer ID): Sl.No = 1, 2, 3, …; Agt. No. = integer ID; **Item of work** = text from **Specification** sheet; other cells empty.
- **Item rows** (under each spec): Sl.No = blank; Agt. No. = full ID (e.g. 1.1, 1.2); **Item of work** = from **Agreement** sheet **Estimate** column (lookup by full ID); Total Qty, Since last Qty, Rate, Unit, Total Amount, Since last Amount as computed.
- **Total Qty** = Bill Qty for that ID in the selected bill; **Since last Qty** = current Bill Qty − previous bill’s Bill Qty for same ID; **Total Amount** = Bill Qty × Rate; **Since last Amount** = Total Amount − previous bill’s amount for same ID.

### Usage (V2)

```bash
streamlit run streamlit_app.py   # then open "V2 Bill" in the sidebar
# or
streamlit run app_bill_v2.py
```

Upload the Excel file, choose sheet names (Bills, Specification, Agreement), select the Bill No to prepare, then click **Prepare Bill (V2)**. Download PDF or Excel from the buttons.

---

## Deploy to Streamlit Community Cloud

1. **Push the app to GitHub** (e.g. to `SeetharamanM/VNBR-Billing`).

2. **Deploy on Streamlit Community Cloud:**
   - Go to [share.streamlit.io](https://share.streamlit.io) and sign in with GitHub.
   - Click **New app**.
   - **Repository**: `SeetharamanM/VNBR-Billing` (or your fork).
   - **Branch**: `main`.
   - **Main file path**: `streamlit_app.py`.
   - Click **Deploy**.

3. The app will build from `requirements.txt` and run. Use the sidebar to open **Main Bill** or **V2 Bill**. No secrets or env vars are required for basic use.

---

## Install

```bash
pip install -r requirements.txt
```

## Notes

- **Close the Excel file** before running; otherwise you may get a permission error.
- Main flow: IDs like `1.1` or `2.3` match Specification by integer part (`1`, `2`); Agreement is matched by full ID.
- V2: Bill No is normalized (e.g. 17, 17.0, "17" → "17") so the dropdown and filters match.
