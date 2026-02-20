"""
PDF Bill Generator V2 – Uses reportlab (no system deps; works on Streamlit Cloud).
"""

import io
import pandas as pd
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import cm
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer


def _cell(val):
    """Coerce value to string for table cell."""
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    if isinstance(val, float):
        try:
            return "%.2f" % val
        except (TypeError, ValueError):
            return str(val)
    return str(val)


def generate_pdf_bill_v2(result_df, bill_no, output_buffer=None):
    """
    Generate PDF from V2 result DataFrame using reportlab.
    result_df: DataFrame with columns Sl.No, Agt. No., Total Qty, Since last Qty, Item of work, Rate, Unit, Total Amount, Since last Amount.
    bill_no: for title block.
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

    # Title
    title_style = ParagraphStyle(
        name="BillTitle",
        parent=styles["Heading1"],
        fontSize=18,
        textColor=colors.HexColor("#1f4788"),
        alignment=1,
        spaceAfter=12,
    )
    elements.append(Paragraph("Bill of Quantities (V2)", title_style))
    elements.append(Spacer(1, 6))

    # Title block table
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

    # Column headers (9 columns)
    col_headers = ["Sl.No", "Agt. No.", "Total Qty", "Since last Qty", "Item of work", "Rate", "Unit", "Total Amount", "Since last Amount"]
    col_widths = [1.0 * cm, 1.3 * cm, 1.4 * cm, 1.4 * cm, 4.5 * cm, 1.4 * cm, 1.0 * cm, 1.6 * cm, 1.6 * cm]
    data = [col_headers]

    for _, row in result_df.iterrows():
        data.append([
            _cell(row.get("Sl.No")),
            _cell(row.get("Agt. No.")),
            _cell(row.get("Total Qty")),
            _cell(row.get("Since last Qty")),
            _cell(row.get("Item of work")),
            _cell(row.get("Rate")),
            _cell(row.get("Unit")),
            _cell(row.get("Total Amount")),
            _cell(row.get("Since last Amount")),
        ])

    t = Table(data, colWidths=col_widths, repeatRows=1)
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#D9E1F2")),
        ("FONTSIZE", (0, 0), (-1, -1), 9),
        ("ALIGN", (0, 0), (0, -1), "CENTER"),
        ("ALIGN", (1, 0), (1, -1), "CENTER"),
        ("ALIGN", (2, 0), (3, -1), "RIGHT"),
        ("ALIGN", (4, 0), (4, -1), "LEFT"),
        ("ALIGN", (5, 0), (5, -1), "RIGHT"),
        ("ALIGN", (6, 0), (6, -1), "CENTER"),
        ("ALIGN", (7, 0), (-1, -1), "RIGHT"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("BOX", (0, 0), (-1, -1), 0.5, colors.black),
        ("INNERGRID", (0, 0), (-1, -1), 0.25, colors.black),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    elements.append(t)

    doc.build(elements)

    if isinstance(output_buffer, io.BytesIO):
        output_buffer.seek(0)
        return output_buffer.getvalue()
    return output_buffer
