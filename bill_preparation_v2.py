"""
Bill Preparation V2 – Select Bill No (Arabic numerals). Output: Sl.No (spec rows only), ID, Total Qty, Since last Qty, Item of work, Rate, Unit, Total Amount, Since last Amount. Spec row per integer ID, then item rows.
"""

import io
import pandas as pd
from pathlib import Path
from bill_preparation import write_bill_excel


def find_col(df, candidates):
    cols = [c for c in df.columns if str(c).strip().lower() in [c2.lower() for c2 in candidates]]
    return cols[0] if cols else None


def get_id_int(val):
    if pd.isna(val):
        return None
    try:
        return int(float(val))
    except (ValueError, TypeError):
        return None


def _normalize_bill_no(val):
    """Normalize Bill No for comparison: 17, 17.0, '17', '17.0' -> '17'."""
    if pd.isna(val):
        return ""
    s = str(val).strip()
    try:
        f = float(s)
        if f == int(f):
            return str(int(f))
        return s
    except (ValueError, TypeError):
        return s


def get_bill_nos(excel_source: str | io.BytesIO, bills_sheet: str = "Bills") -> list:
    """Return list of Bill Nos from Bills sheet (order preserved). Bill No is in Arabic number system."""
    xl = pd.ExcelFile(excel_source, engine="openpyxl")
    if bills_sheet not in xl.sheet_names:
        return []
    df = pd.read_excel(excel_source, sheet_name=bills_sheet, engine="openpyxl")
    col = find_col(df, ["Bill No", "BillNo", "Bill_No"])
    if not col:
        return []
    seen = set()
    out = []
    for v in df[col].drop_duplicates():
        n = _normalize_bill_no(v)
        if n and n not in seen:
            seen.add(n)
            out.append(n)
    return out


def prepare_bills_v2(
    excel_source: str | io.BytesIO,
    selected_bill_no: str,
    output_path: str | None = None,
    bills_sheet: str = "Bills",
    spec_sheet: str = "Specification",
    agreement_sheet: str = "Agreement",
) -> tuple[pd.DataFrame, str]:
    """
    Prepare bill for selected_bill_no. Output columns: Sl.No (spec rows only), ID, Total Qty, Since last Qty, Item of work, Rate, Unit, Total Amount, Since last Amount.
    Returns (result DataFrame, bill_no for title).
    """
    xl = pd.ExcelFile(excel_source, engine="openpyxl")
    sheet_names = xl.sheet_names
    if bills_sheet not in sheet_names:
        raise ValueError(f'Sheet "{bills_sheet}" not found. Available: {sheet_names}')

    df_bills = pd.read_excel(excel_source, sheet_name=bills_sheet, engine="openpyxl")
    df_spec = pd.read_excel(excel_source, sheet_name=spec_sheet, engine="openpyxl") if spec_sheet in sheet_names else None
    df_agmt = pd.read_excel(excel_source, sheet_name=agreement_sheet, engine="openpyxl") if agreement_sheet in sheet_names else None

    col_bill_no = find_col(df_bills, ["Bill No", "BillNo", "Bill_No"])
    col_qty = find_col(df_bills, ["Bill Qty", "Qty", "Quantity"])
    col_id = find_col(df_bills, ["ID"])

    if not col_bill_no or not col_qty or not col_id:
        raise ValueError(f'Bills sheet must have Bill No, Bill Qty (or Qty), and ID. Columns: {list(df_bills.columns)}')

    # Specification by integer ID
    spec_map = {}
    if df_spec is not None:
        col_spec = find_col(df_spec, ["Specification", "Spec"])
        col_id_spec = find_col(df_spec, ["ID"])
        if col_spec and col_id_spec:
            for _, row in df_spec.iterrows():
                idi = get_id_int(row[col_id_spec])
                if idi is not None:
                    spec_map[idi] = str(row[col_spec]) if pd.notna(row[col_spec]) else ""

    # Rate, Unit and Item of work from Agreement – "Estimate" column (lookup by full ID) for item rows under each specification row
    rate_map = {}
    unit_map = {}
    item_of_work_map = {}
    if df_agmt is not None:
        col_rate = find_col(df_agmt, ["Rate"])
        col_unit = find_col(df_agmt, ["Unit"])
        col_item = find_col(df_agmt, ["Estimate"]) or find_col(df_agmt, ["Item of work", "Item", "Description", "Work Item"])  # Use Estimate from Agreement only
        col_id_agmt = find_col(df_agmt, ["ID"])
        if col_id_agmt:
            for _, row in df_agmt.iterrows():
                id_val = row[col_id_agmt]
                if pd.isna(id_val):
                    continue
                try:
                    rate_map[float(id_val)] = row[col_rate] if col_rate else 0
                    rate_map[str(id_val).strip()] = rate_map[float(id_val)]
                    rate_map[id_val] = rate_map[float(id_val)]
                    if col_unit:
                        unit_map[float(id_val)] = row[col_unit]
                        unit_map[str(id_val).strip()] = unit_map[float(id_val)]
                        unit_map[id_val] = unit_map[float(id_val)]
                    if col_item:
                        item_text = str(row[col_item]) if pd.notna(row[col_item]) else ""
                        item_of_work_map[float(id_val)] = item_text
                        item_of_work_map[str(id_val).strip()] = item_text
                        item_of_work_map[id_val] = item_text
                except (ValueError, TypeError):
                    pass

    # Normalize selected_bill_no for comparison (17.0 / "17" -> "17")
    selected = _normalize_bill_no(selected_bill_no)

    # Build all items with Amount and bill order (use normalized Bill No)
    items = []
    for _, row in df_bills.iterrows():
        bill_no_val = row[col_bill_no]
        bill_no_str = _normalize_bill_no(bill_no_val)
        id_val = row[col_id]
        try:
            qty_val = float(row[col_qty]) if pd.notna(row[col_qty]) else 0
        except (ValueError, TypeError):
            qty_val = 0
        rate = rate_map.get(id_val) or rate_map.get(float(id_val)) if id_val is not None else 0
        try:
            rate_val = float(rate) if pd.notna(rate) else 0
        except (ValueError, TypeError):
            rate_val = 0
        unit = unit_map.get(id_val) or unit_map.get(float(id_val)) if id_val is not None else "Nos"
        if unit is None or (isinstance(unit, float) and pd.isna(unit)):
            unit = "Nos"
        amount = round(qty_val * rate_val, 2)
        idi = get_id_int(id_val)
        spec = spec_map.get(idi, "") if idi is not None else ""
        item_of_work = item_of_work_map.get(id_val) or item_of_work_map.get(float(id_val)) if id_val is not None else ""
        items.append({
            "Bill No": bill_no_str,
            "Agt No": id_val,
            "Int ID": idi,
            "Bill Qty": qty_val,
            "Amount": amount,
            "Rate": rate_val,
            "Unit": unit,
            "Specification": spec,
            "Item of work": item_of_work,
        })

    if not items:
        result = pd.DataFrame(columns=["Sl.No", "Agt. No.", "Total Qty", "Since last Qty", "Item of work", "Rate", "Unit", "Total Amount", "Since last Amount"])
        return result, selected

    df = pd.DataFrame(items)
    bill_order = df["Bill No"].drop_duplicates().tolist()
    by_bill = {b: df[df["Bill No"] == b] for b in bill_order}

    if selected not in bill_order:
        result = pd.DataFrame(columns=["Sl.No", "Agt. No.", "Total Qty", "Since last Qty", "Item of work", "Rate", "Unit", "Total Amount", "Since last Amount"])
        return result, selected

    # Find selected bill index (previous bill = bill no. 16 when current is 17)
    try:
        idx_selected = bill_order.index(selected)
    except ValueError:
        result = pd.DataFrame(columns=["Sl.No", "Agt. No.", "Total Qty", "Since last Qty", "Item of work", "Rate", "Unit", "Total Amount", "Since last Amount"])
        return result, selected

    # Previous bill: per-ID Bill Qty and Amount (for same ID in bill no. 16 when current is 17)
    prev_qty_by_id = {}
    prev_amt_by_id = {}
    if idx_selected > 0:
        prev_bill = bill_order[idx_selected - 1]
        prev_df = by_bill[prev_bill]
        for _, pr in prev_df.iterrows():
            agt = pr["Agt No"]
            prev_qty_by_id[agt] = prev_qty_by_id.get(agt, 0) + pr["Bill Qty"]
            prev_amt_by_id[agt] = prev_amt_by_id.get(agt, 0) + pr["Amount"]
        for k in prev_qty_by_id:
            prev_qty_by_id[k] = round(prev_qty_by_id[k], 2)
            prev_amt_by_id[k] = round(prev_amt_by_id[k], 2)

    sub = by_bill[selected]
    # Group by integer part of ID (preserve order of first occurrence)
    sub_df = pd.DataFrame(sub)
    int_ids = []
    for _, r in sub_df.iterrows():
        idi = r.get("Int ID")
        if idi is not None and idi not in int_ids:
            int_ids.append(idi)

    out_rows = []
    sl_no_spec = 1
    for int_id in int_ids:
        group = sub_df[sub_df["Int ID"] == int_id]
        spec_text = group["Specification"].iloc[0] if len(group) and pd.notna(group["Specification"].iloc[0]) else ""
        # Specification row: Sl.No only here, integer ID and specification in one row
        out_rows.append({
            "Sl.No": str(sl_no_spec),
            "Agt. No.": int_id,
            "Total Qty": "",
            "Since last Qty": "",
            "Item of work": spec_text,
            "Rate": "",
            "Unit": "",
            "Total Amount": "",
            "Since last Amount": "",
        })
        sl_no_spec += 1
        # Item rows under each specification row: Sl.No blank, ID=full (e.g. 1.1, 1.2), Total Qty, Since last Qty, Item of work=Agreement "Estimate" column (lookup by full ID), Rate, Unit, Total Amount, Since last Amount
        for _, r in group.iterrows():
            agt_no = r["Agt No"]
            bill_qty = r["Bill Qty"]
            total_amount_row = round(bill_qty * r["Rate"], 2)
            prev_qty = prev_qty_by_id.get(agt_no, 0)
            prev_amt = prev_amt_by_id.get(agt_no, 0)
            since_last_qty = round(bill_qty - prev_qty, 2)
            since_last_amt = round(total_amount_row - prev_amt, 2)
            out_rows.append({
                "Sl.No": "",
                "Agt. No.": agt_no,
                "Total Qty": bill_qty,
                "Since last Qty": since_last_qty,
                "Item of work": r.get("Item of work", ""),
                "Rate": r["Rate"],
                "Unit": r["Unit"],
                "Total Amount": total_amount_row,
                "Since last Amount": since_last_amt,
            })

    result = pd.DataFrame(out_rows)

    # Last rows total for Total Amount and Since last Amount (rounded to 2 digits); sum only numeric item rows
    total_amt_numeric = pd.to_numeric(result["Total Amount"], errors="coerce")
    since_amt_numeric = pd.to_numeric(result["Since last Amount"], errors="coerce")
    sum_total_amt = round(total_amt_numeric.sum(), 2)
    sum_since_last_amt = round(since_amt_numeric.sum(), 2)
    result = pd.concat([
        result,
        pd.DataFrame([{
            "Sl.No": "",
            "Agt. No.": "",
            "Total Qty": "",
            "Since last Qty": "",
            "Item of work": "Total",
            "Rate": "",
            "Unit": "",
            "Total Amount": sum_total_amt,
            "Since last Amount": sum_since_last_amt,
        }]),
    ], ignore_index=True)

    # Bottom totals: calculate for both Total Amount and Since last Amount (each rounded to 2 digits)
    tender_pct = 5.81
    gst_pct = 18

    # Chain based on Total Amount column total
    basic_total = round(sum_total_amt, 2)
    tender_total = round(basic_total * (tender_pct / 100), 2)
    total_value_total = round(basic_total + tender_total, 2)
    gst_total = round(total_value_total * (gst_pct / 100), 2)
    total_with_gst_total = round(total_value_total + gst_total, 2)

    # Chain based on Since last Amount column total
    basic_since = round(sum_since_last_amt, 2)
    tender_since = round(basic_since * (tender_pct / 100), 2)
    total_value_since = round(basic_since + tender_since, 2)
    gst_since = round(total_value_since * (gst_pct / 100), 2)
    total_with_gst_since = round(total_value_since + gst_since, 2)

    result = pd.concat([
        result,
        pd.DataFrame([
            {"Sl.No": "", "Agt. No.": "", "Total Qty": "", "Since last Qty": "", "Item of work": "Basic Value of Work done", "Rate": "", "Unit": "", "Total Amount": basic_total, "Since last Amount": basic_since},
            {"Sl.No": "", "Agt. No.": "", "Total Qty": "", "Since last Qty": "", "Item of work": f"Add Tender percentage @ {tender_pct}% above ER (2023-2024)", "Rate": "", "Unit": "", "Total Amount": tender_total, "Since last Amount": tender_since},
            {"Sl.No": "", "Agt. No.": "", "Total Qty": "", "Since last Qty": "", "Item of work": "Total Value of Workdone", "Rate": "", "Unit": "", "Total Amount": total_value_total, "Since last Amount": total_value_since},
            {"Sl.No": "", "Agt. No.": "", "Total Qty": "", "Since last Qty": "", "Item of work": f"GST @ {gst_pct}%", "Rate": "", "Unit": "", "Total Amount": gst_total, "Since last Amount": gst_since},
            {"Sl.No": "", "Agt. No.": "", "Total Qty": "", "Since last Qty": "", "Item of work": "Total Value of Workdone with GST", "Rate": "", "Unit": "", "Total Amount": total_with_gst_total, "Since last Amount": total_with_gst_since},
        ]),
    ], ignore_index=True)
    result["Sl.No"] = result["Sl.No"].astype(str).replace("nan", "")
    result["Agt. No."] = result["Agt. No."].astype(str).replace("nan", "")

    if output_path:
        write_bill_excel(result, output_path, bill_no=selected)
        print(f"Bill saved to: {output_path}")

    return result, selected
