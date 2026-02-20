"""
PDF Bill Generator – Uses reportlab (no system deps; works on Streamlit Cloud).
Generates PDF bills with specifications as headers and items grouped below.
"""

import io
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import cm
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer


def _cell(val):
    if val is None:
        return ""
    if isinstance(val, float):
        try:
            return "%.2f" % val
        except (TypeError, ValueError):
            return str(val)
    return str(val)


def generate_pdf_bill(groups, output_buffer=None):
    """
    Generate PDF bill from grouped items using reportlab.
    groups: List of tuples (int_id, items) where items is list of dicts with
            Specification, ID, Quantity, Work Item/Item of work, Rate, Unit, Amount.
    output_buffer: BytesIO or None to return bytes.
    """
    if output_buffer is None:
        output_buffer = io.BytesIO()

    doc = SimpleDocTemplate(
        output_buffer,
        pagesize=A4,
        leftMargin=1 * cm,
        rightMargin=1 * cm,
        topMargin=1 * cm,
        bottomMargin=1 * cm,
    )
    styles = getSampleStyleSheet()
    elements = []

    bill_no = ""
    for int_id, items in groups:
        for item in items:
            bill_no = str(item.get("Bill No", "") or "")
            if bill_no:
                break
        if bill_no:
            break

    total_amount = 0
    for int_id, items in groups:
        for item in items:
            total_amount += item.get("Amount", 0) or 0
    tender_pct = 5.81
    tender_amount = round(total_amount * (tender_pct / 100), 2)
    total_value = round(total_amount + tender_amount, 2)
    gst_pct = 18
    gst_amount = round(total_value * (gst_pct / 100), 2)
    total_with_gst = round(total_value + gst_amount, 2)

    # Title
    title_style = ParagraphStyle(
        name="BillTitle",
        parent=styles["Heading1"],
        fontSize=18,
        textColor=colors.HexColor("#1f4788"),
        alignment=1,
        spaceAfter=12,
    )
    elements.append(Paragraph("Bill of Quantities", title_style))
    elements.append(Spacer(1, 6))

    # Title block
    title_data = [
        [f"Bill No. {bill_no}"],
        ["Construction of Vaigai River North Bank Road Km 0/0 - 8/0 from Kamarajar Bridge to Varanasi Kanniyakumari Road (NH 44) Near Samayanallur"],
    ]
    title_table = Table(title_data, colWidths=[16 * cm])
    title_table.setStyle(TableStyle([
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("FONTSIZE", (0, 0), (-1, -1), 10),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("BOX", (0, 0), (-1, -1), 0.5, colors.black),
        ("TOPPADDING", (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
    ]))
    elements.append(title_table)
    elements.append(Spacer(1, 10))

    # Column headers (7 columns)
    col_headers = ["Sl.No", "ID", "Qty", "Item of work", "Rate", "Unit", "Amount"]
    col_widths = [1.0 * cm, 1.3 * cm, 1.4 * cm, 6.0 * cm, 1.8 * cm, 1.2 * cm, 1.8 * cm]
    all_data = [col_headers]

    sl_no = 1
    for int_id, items in groups:
        spec_text = items[0].get("Specification", "") if items else ""
        all_data.append([
            str(sl_no),
            str(int_id),
            "",
            str(spec_text),
            "",
            "",
            "",
        ])
        sl_no += 1
        for item in items:
            qty = item.get("Quantity", 0) or 0
            rate = item.get("Rate", item.get("Rate Unit", 0)) or 0
            amount = item.get("Amount", 0) or 0
            work_item = item.get("Work Item", item.get("Item of work", "")) or ""
            unit = item.get("Unit", "Nos") or "Nos"
            full_id = item.get("ID", "") or ""
            all_data.append([
                "",
                str(full_id),
                _cell(qty),
                str(work_item),
                _cell(rate),
                str(unit),
                _cell(amount),
            ])

    # Total row
    all_data.append(["", "", "", "TOTAL", "", "", _cell(total_amount)])

    t = Table(all_data, colWidths=col_widths, repeatRows=1)
    style = TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#D9E1F2")),
        ("FONTSIZE", (0, 0), (-1, -1), 9),
        ("ALIGN", (0, 0), (1, -1), "CENTER"),
        ("ALIGN", (2, 0), (2, -1), "RIGHT"),
        ("ALIGN", (3, 0), (3, -1), "LEFT"),
        ("ALIGN", (4, 0), (4, -1), "RIGHT"),
        ("ALIGN", (5, 0), (5, -1), "CENTER"),
        ("ALIGN", (6, 0), (6, -1), "RIGHT"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("BOX", (0, 0), (-1, -1), 0.5, colors.black),
        ("INNERGRID", (0, 0), (-1, -1), 0.25, colors.black),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ])
    # Spec rows: blue background (find by row index: after header, rows that have non-empty col 3 and empty col 6)
    n = len(all_data)
    for i in range(1, n):
        if i < n and all_data[i][6] == "" and all_data[i][3] != "" and all_data[i][2] == "":
            style.add("BACKGROUND", (0, i), (-1, i), colors.HexColor("#4472C4"))
            style.add("TEXTCOLOR", (0, i), (-1, i), colors.white)
    # Total row (last data row before summary) and summary rows
    for i in range(1, n):
        if all_data[i][3] == "TOTAL":
            style.add("BACKGROUND", (0, i), (-1, i), colors.HexColor("#D9E1F2"))
            break
    t.setStyle(style)
    elements.append(t)
    elements.append(Spacer(1, 8))

    # Summary table (5 rows)
    summary_data = [
        ["", "", "", "Basic Value of Work done", "", "", _cell(total_amount)],
        ["", "", "", f"Add Tender percentage @ {tender_pct}% above ER (2023-2024)", "", "", _cell(tender_amount)],
        ["", "", "", "Total Value of Workdone", "", "", _cell(total_value)],
        ["", "", "", f"GST @ {gst_pct}%", "", "", _cell(gst_amount)],
        ["", "", "", "Total Value of Workdone with GST", "", "", _cell(total_with_gst)],
    ]
    t2 = Table(summary_data, colWidths=col_widths)
    t2.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#D9E1F2")),
        ("FONTSIZE", (0, 0), (-1, -1), 9),
        ("ALIGN", (3, 0), (3, -1), "LEFT"),
        ("ALIGN", (6, 0), (6, -1), "RIGHT"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("BOX", (0, 0), (-1, -1), 0.5, colors.black),
        ("INNERGRID", (0, 0), (-1, -1), 0.25, colors.black),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    elements.append(t2)

    doc.build(elements)

    if isinstance(output_buffer, io.BytesIO):
        output_buffer.seek(0)
        return output_buffer.getvalue()
    return output_buffer
