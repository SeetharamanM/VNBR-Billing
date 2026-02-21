"""
Bill Preparation App

Reads data from Excel workbook with sheets:
  - Bills: Bill No, Bill Qty, ID
  - Specification: Specification, ID
  - Agreement: Rate, ID (and Agt. No if present)

Matches records using integer portion of ID.
Output columns: Sl.No, Agt. No, Quantity, Specification, Rate Unit, Amount
"""

import io
import pandas as pd
import argparse
from pathlib import Path


def write_bill_excel(result, dest, sorted_groups=None, bill_no=None):
    """Write result DataFrame to Excel with title block (Bill No. and project name) above column headers.
    dest: file path (str) or file-like object (e.g. BytesIO).
    sorted_groups: optional, used to get bill_no from first item if bill_no not provided.
    bill_no: optional, used directly for title when provided.
    """
    if bill_no is None and sorted_groups is not None:
        bill_no = ""
        for _id, items in sorted_groups:
            if items:
                bill_no = str(items[0].get("Bill No", ""))
                break
    elif bill_no is None and "Bill No" in result.columns:
        first = result["Bill No"].dropna()
        bill_no = str(first.iloc[0]) if len(first) else ""
    else:
        bill_no = bill_no or ""
    title_row2 = "Construction of Vaigai River North Bank Road Km 0/0 - 8/0 from Kamarajar Bridge to Varanasi Kanniyakumari Road (NH 44) Near Samayanallur"
    ncols = len(result.columns)
    merge_range = f"A1:{chr(64 + ncols)}1" if ncols <= 26 else "A1:G1"
    merge_range2 = f"A2:{chr(64 + ncols)}2" if ncols <= 26 else "A2:G2"
    with pd.ExcelWriter(dest, engine="openpyxl") as writer:
        result.to_excel(writer, index=False, sheet_name="Sheet1", startrow=2)
        ws = writer.sheets["Sheet1"]
        from openpyxl.styles import Alignment
        ws.cell(row=1, column=1, value=f"Bill No. {bill_no}")
        ws.cell(row=1, column=1).alignment = Alignment(horizontal="center")
        ws.merge_cells(merge_range)
        ws.cell(row=2, column=1, value=title_row2)
        ws.cell(row=2, column=1).alignment = Alignment(horizontal="center", wrap_text=True)
        ws.merge_cells(merge_range2)


def get_id_int(val):
    """Extract integer portion from ID (handles 1.1, 1, '1.2', etc.)."""
    if pd.isna(val):
        return None
    try:
        return int(float(val))
    except (ValueError, TypeError):
        return None


def prepare_bills(
    excel_source: str | io.BytesIO,
    output_path: str | None = None,
    bills_sheet: str = "Bills",
    spec_sheet: str = "Specification",
    agreement_sheet: str = "Agreement",
    use_withheld_qty: bool = False,
) -> pd.DataFrame:
    """
    Prepare bill from Excel workbook.

    If use_withheld_qty is True, Bills sheet must have Total Qty and Agt Qty (or Agt. Qty);
    Quantity in output = Total Qty - Agt Qty per row. Otherwise uses Bill Qty (or Qty/Quantity).

    Returns DataFrame with columns: Sl.No, Agt. No, Quantity, Specification, Rate Unit, Amount
    """
    # Normalize column names (case-insensitive match)
    def find_col(df, candidates):
        cols = [c for c in df.columns if str(c).strip().lower() in [c2.lower() for c2 in candidates]]
        return cols[0] if cols else None

    # Load sheets (excel_source can be file path or BytesIO)
    xl = pd.ExcelFile(excel_source, engine="openpyxl")
    sheet_names = xl.sheet_names

    if bills_sheet not in sheet_names:
        raise ValueError(f'Sheet "{bills_sheet}" not found. Available: {sheet_names}')

    df_bills = pd.read_excel(excel_source, sheet_name=bills_sheet, engine="openpyxl")
    df_spec = pd.read_excel(excel_source, sheet_name=spec_sheet, engine="openpyxl") if spec_sheet in sheet_names else None
    df_agmt = pd.read_excel(excel_source, sheet_name=agreement_sheet, engine="openpyxl") if agreement_sheet in sheet_names else None

    col_bill_no = find_col(df_bills, ["Bill No", "BillNo", "Bill_No"])
    col_qty = None if use_withheld_qty else find_col(df_bills, ["Bill Qty", "Qty", "Quantity"])
    col_total_qty = find_col(df_bills, ["Total Qty", "Total Qty"])
    col_agt_qty = find_col(df_bills, ["Agt Qty", "Agt. Qty", "Agt Qty"])
    col_id_bills = find_col(df_bills, ["ID"])

    if not col_bill_no:
        raise ValueError(f'Column "Bill No" not found in {bills_sheet}. Columns: {list(df_bills.columns)}')
    if use_withheld_qty:
        if not col_total_qty:
            raise ValueError(f'Column "Total Qty" not found in {bills_sheet}. Columns: {list(df_bills.columns)}')
        if not col_agt_qty:
            raise ValueError(f'Column "Agt Qty" (or "Agt. Qty") not found in {bills_sheet}. Columns: {list(df_bills.columns)}')
    elif not col_qty:
        raise ValueError(f'Column "Bill Qty" or "Qty" not found in {bills_sheet}. Columns: {list(df_bills.columns)}')
    if not col_id_bills:
        raise ValueError(f'Column "ID" not found in {bills_sheet}. Columns: {list(df_bills.columns)}')

    # Build ID -> value lookup
    # Specification map: integer ID -> specification text (for headers)
    spec_map = {}
    # Work items map: exact ID -> work item description (for decimal IDs)
    work_item_map = {}
    if df_spec is not None:
        col_spec = find_col(df_spec, ["Specification", "Spec"])
        col_id_spec = find_col(df_spec, ["ID"])
        if col_spec and col_id_spec:
            for _, row in df_spec.iterrows():
                id_val = row[col_id_spec]
                if pd.isna(id_val):
                    continue
                try:
                    id_float = float(id_val)
                    idi = int(id_float)
                    spec_text = str(row[col_spec]) if pd.notna(row[col_spec]) else ""
                    id_str = str(id_val).strip()
                    # If ID is integer (like 1.0), store as specification header
                    if id_float == idi:
                        spec_map[idi] = spec_text
                    else:
                        # Decimal ID - store as work item (store with multiple keys)
                        work_item_map[id_val] = spec_text
                        work_item_map[id_float] = spec_text
                        work_item_map[id_str] = spec_text
                except (ValueError, TypeError):
                    pass

    # Rate map: exact ID -> rate (match by exact ID)
    rate_map = {}
    agt_map = {}
    unit_map = {}
    # Estimate from Agreement sheet: exact ID -> estimate (for item rows Item of work column)
    estimate_agmt = {}
    if df_agmt is not None:
        col_rate = find_col(df_agmt, ["Rate"])
        col_agt = find_col(df_agmt, ["Agt. No", "Agt No", "Agreement No", "Agt"])
        col_unit = find_col(df_agmt, ["Unit"])
        col_estimate = find_col(df_agmt, ["Estimate"])
        col_id_agmt = find_col(df_agmt, ["ID"])
        if col_id_agmt:
            for _, row in df_agmt.iterrows():
                id_val = row[col_id_agmt]
                if pd.isna(id_val):
                    continue
                try:
                    id_normalized = float(id_val)
                    id_str = str(id_val).strip()
                    if col_rate:
                        rate_map[id_normalized] = row[col_rate]
                        rate_map[id_str] = row[col_rate]
                        rate_map[id_val] = row[col_rate]
                    if col_agt:
                        agt_map[id_normalized] = row[col_agt]
                        agt_map[id_str] = row[col_agt]
                        agt_map[id_val] = row[col_agt]
                    if col_unit:
                        unit_map[id_normalized] = row[col_unit]
                        unit_map[id_str] = row[col_unit]
                        unit_map[id_val] = row[col_unit]
                    if col_estimate:
                        est_text = str(row[col_estimate]) if pd.notna(row[col_estimate]) else ""
                        estimate_agmt[id_normalized] = est_text
                        estimate_agmt[id_str] = est_text
                        estimate_agmt[id_val] = est_text
                except (ValueError, TypeError):
                    pass

    # Build bill items grouped by integer ID
    items_by_int_id = {}  # {int_id: [items]}
    
    for idx, row in df_bills.iterrows():
        bill_no = row[col_bill_no]
        if use_withheld_qty:
            try:
                total_q = float(row[col_total_qty]) if pd.notna(row[col_total_qty]) else 0
            except (ValueError, TypeError):
                total_q = 0
            try:
                agt_q = float(row[col_agt_qty]) if pd.notna(row[col_agt_qty]) else 0
            except (ValueError, TypeError):
                agt_q = 0
            withheld = total_q - agt_q
            qty = withheld if withheld > 0 else 0  # only positive; neglect 0 and negative
        else:
            qty = row[col_qty]
        id_val = row[col_id_bills]
        idi = get_id_int(id_val)
        if idi is None:
            continue

        # Specification: from Specification sheet (for spec row Item of work)
        spec = spec_map.get(idi, "")
        # Rate and Item of work by exact ID - from Agreement sheet
        try:
            id_float = float(id_val)
            id_str = str(id_val).strip()
            rate = rate_map.get(id_val) or rate_map.get(id_float) or rate_map.get(id_str) or 0
            work_item = estimate_agmt.get(id_val) or estimate_agmt.get(id_float) or estimate_agmt.get(id_str) or work_item_map.get(id_val) or work_item_map.get(id_float) or work_item_map.get(id_str) or ""
            agt_no = agt_map.get(id_val) or agt_map.get(id_float) or agt_map.get(id_str) or idi
            unit = unit_map.get(id_val) or unit_map.get(id_float) or unit_map.get(id_str) or "Nos"
        except (ValueError, TypeError):
            rate = 0
            work_item = ""
            agt_no = idi
            unit = "Nos"

        try:
            qty_val = float(qty) if pd.notna(qty) else 0
        except (ValueError, TypeError):
            qty_val = 0
        if use_withheld_qty and qty_val <= 0:
            continue  # don't show lines with 0 or negative withheld qty
        try:
            rate_val = float(rate) if pd.notna(rate) else 0
        except (ValueError, TypeError):
            rate_val = 0

        amount = round(qty_val * rate_val, 2)

        item = {
            "ID": id_val,  # Full ID for item rows
            "Int ID": idi,  # Integer part for spec row
            "Bill No": bill_no,
            "Agt. No": agt_no,
            "Quantity": qty_val,
            "Specification": spec,  # From Specification sheet (for spec row)
            "Work Item": work_item,  # From Agreement sheet (for item rows)
            "Rate": rate_val,
            "Unit": unit,
            "Amount": amount,
        }
        
        if idi not in items_by_int_id:
            items_by_int_id[idi] = []
        items_by_int_id[idi].append(item)
    
    # Sort by integer ID
    sorted_groups = sorted(items_by_int_id.items())
    
    # Build flat DataFrame for backward compatibility
    rows = []
    sl_no = 1
    for int_id, items in sorted_groups:
        # Spec row (Sl.No only, ID=integer part, Item of work=Specification from Specification sheet)
        rows.append({
            "Sl.No": str(sl_no),
            "ID": int_id,
            "Qty": "",
            "Item of work": items[0].get("Specification", "") if items else "",
            "Rate": "",
            "Unit": "",
            "Amount": "",
        })
        for item in items:
            rows.append({
                "Sl.No": "",
                "ID": item["ID"],  # Full ID
                "Qty": item["Quantity"],
                "Item of work": item.get("Work Item", ""),  # From Agreement
                "Rate": item.get("Rate", item.get("Rate Unit", 0)),
                "Unit": item.get("Unit", "Nos"),
                "Amount": item["Amount"],
            })
        sl_no += 1
    
    # Add summary rows: Basic Value, Tender %, Total Value, GST, Total with GST
    total_amount = sum(item["Amount"] for _, items in sorted_groups for item in items)
    tender_pct = 5.81
    tender_amount = round(total_amount * (tender_pct / 100), 2)
    total_value = round(total_amount + tender_amount, 2)
    gst_pct = 18
    gst_amount = round(total_value * (gst_pct / 100), 2)
    total_with_gst = round(total_value + gst_amount, 2)
    rows.extend([
        {"Sl.No": "", "ID": "", "Qty": "", "Item of work": "Basic Value of Work done", "Rate": "", "Unit": "", "Amount": total_amount},
        {"Sl.No": "", "ID": "", "Qty": "", "Item of work": f"Add Tender percentage @ {tender_pct}% above ER (2023-2024)", "Rate": "", "Unit": "", "Amount": tender_amount},
        {"Sl.No": "", "ID": "", "Qty": "", "Item of work": "Total Value of Workdone", "Rate": "", "Unit": "", "Amount": total_value},
        {"Sl.No": "", "ID": "", "Qty": "", "Item of work": f"GST @ {gst_pct}%", "Rate": "", "Unit": "", "Amount": gst_amount},
        {"Sl.No": "", "ID": "", "Qty": "", "Item of work": "Total Value of Workdone with GST", "Rate": "", "Unit": "", "Amount": total_with_gst},
    ])
    
    result = pd.DataFrame(rows)
    # Sl.No and ID mix int/float with ""; keep as string so Streamlit/PyArrow does not infer int64 and fail
    result["Sl.No"] = result["Sl.No"].astype(str).replace("nan", "")
    result["ID"] = result["ID"].astype(str).replace("nan", "")

    if output_path:
        write_bill_excel(result, output_path, sorted_groups=sorted_groups)
        print(f"Bill saved to: {output_path}")

    return result, sorted_groups


def main():
    parser = argparse.ArgumentParser(description="Prepare bills from Excel workbook")
    parser.add_argument(
        "input",
        nargs="?",
        default="BOQ.xlsx",
        help="Input Excel file (default: BOQ.xlsx)",
    )
    parser.add_argument(
        "-o", "--output",
        help="Output Excel file for prepared bill (default: input_bill.xlsx)",
    )
    parser.add_argument(
        "--bills-sheet",
        default="Bills",
        help='Name of Bills sheet (default: "Bills")',
    )
    parser.add_argument(
        "--spec-sheet",
        default="Specification",
        help='Name of Specification sheet (default: "Specification")',
    )
    parser.add_argument(
        "--agreement-sheet",
        default="Agreement",
        help='Name of Agreement sheet (default: "Agreement")',
    )
    args = parser.parse_args()

    input_path = Path(args.input)
    if not input_path.exists():
        print(f"Error: File not found: {input_path}")
        return 1

    output_path = args.output
    if not output_path:
        output_path = str(input_path.parent / f"{input_path.stem}_bill.xlsx")

    try:
        df, groups = prepare_bills(
            str(input_path),
            output_path=output_path,
            bills_sheet=args.bills_sheet,
            spec_sheet=args.spec_sheet,
            agreement_sheet=args.agreement_sheet,
        )
        print(df.to_string(index=False))
        return 0
    except Exception as e:
        print(f"Error: {e}")
        return 1


if __name__ == "__main__":
    exit(main())
