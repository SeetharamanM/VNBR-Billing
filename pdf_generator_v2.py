"""
PDF Bill Generator V2 – Template with Sl.No, Agt No, Bill Qty, Since Last Qty, Total Qty, Corresponding total Amt, Previous amount.
"""

import io
from pathlib import Path
import pandas as pd
from jinja2 import Environment, FileSystemLoader, select_autoescape
from xhtml2pdf import pisa


def _format_row(row):
    """Format numeric fields for display; return dict of strings."""
    numeric_cols = ("Total Qty", "Since last Qty", "Rate", "Total Amount", "Since last Amount")
    out = {}
    for k, v in row.items():
        if v is None or (isinstance(v, float) and pd.isna(v)):
            out[k] = ""
        elif k in numeric_cols:
            try:
                out[k] = "%.2f" % float(v)
            except (TypeError, ValueError):
                out[k] = str(v) if v != "" else ""
        else:
            out[k] = str(v) if v != "" else ""
    return out


def generate_pdf_bill_v2(result_df, bill_no, output_buffer=None):
    """
    Generate PDF from V2 result DataFrame.
    result_df: DataFrame with columns Sl.No, ID, Total Qty, Since last Qty, Item of work, Rate, Unit, Total Amount, Since last Amount.
    bill_no: for title block.
    """
    rows = []
    for _, row in result_df.iterrows():
        rows.append(_format_row(row.to_dict()))
    template_dir = Path(__file__).parent / "templates"
    env = Environment(
        loader=FileSystemLoader(str(template_dir)),
        autoescape=select_autoescape(["html", "xml"]),
    )
    template = env.get_template("bill_template_v2.html")
    html_content = template.render(bill_no=bill_no, rows=rows)
    if output_buffer is None:
        output_buffer = io.BytesIO()
    pisa_status = pisa.CreatePDF(html_content, dest=output_buffer, encoding="utf-8")
    if pisa_status.err:
        raise Exception(f"Error generating PDF: {pisa_status.err}")
    if isinstance(output_buffer, io.BytesIO):
        output_buffer.seek(0)
        return output_buffer.getvalue()
    return output_buffer
