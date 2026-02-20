"""
PDF Bill Generator using Jinja2 Templates and xhtml2pdf

Generates PDF bills with specifications as headers and items grouped below.
"""

import io
import os
from pathlib import Path
from jinja2 import Environment, FileSystemLoader, select_autoescape
from xhtml2pdf import pisa


def generate_pdf_bill(groups, output_buffer=None):
    """
    Generate PDF bill from grouped items using Jinja template.
    
    Args:
        groups: List of tuples (int_id, items) where items is list of dicts
        output_buffer: BytesIO buffer or None to return bytes
    
    Returns:
        bytes if output_buffer is None, else writes to buffer
    """
    # Get template directory
    template_dir = Path(__file__).parent / "templates"
    env = Environment(
        loader=FileSystemLoader(str(template_dir)),
        autoescape=select_autoescape(['html', 'xml'])
    )
    
    # Load template
    template = env.get_template("bill_template.html")
    
    # Bill No from first item (Bills sheet)
    bill_no = ""
    for int_id, items in groups:
        for item in items:
            bill_no = item.get("Bill No", "")
            if bill_no != "":
                break
        if bill_no != "":
            break
    
    # Calculate totals
    sl_no = 1
    total_amount = 0
    for int_id, items in groups:
        for item in items:
            total_amount += item.get("Amount", 0)
    
    # Summary: Basic value, Tender %, Total value, GST, Total with GST
    tender_pct = 5.81
    tender_amount = round(total_amount * (tender_pct / 100), 2)
    total_value = round(total_amount + tender_amount, 2)
    gst_pct = 18
    gst_amount = round(total_value * (gst_pct / 100), 2)
    total_with_gst = round(total_value + gst_amount, 2)
    
    # Render template
    html_content = template.render(
        groups=groups,
        bill_no=bill_no,
        total_amount=total_amount,
        tender_pct=tender_pct,
        tender_amount=tender_amount,
        total_value=total_value,
        gst_pct=gst_pct,
        gst_amount=gst_amount,
        total_with_gst=total_with_gst
    )
    
    # Convert HTML to PDF using xhtml2pdf
    if output_buffer is None:
        output_buffer = io.BytesIO()
    
    # Create PDF from HTML string
    pisa_status = pisa.CreatePDF(
        html_content,
        dest=output_buffer,
        encoding='utf-8'
    )
    
    if pisa_status.err:
        raise Exception(f"Error generating PDF: {pisa_status.err}")
    
    if isinstance(output_buffer, io.BytesIO):
        output_buffer.seek(0)
        return output_buffer.getvalue()
    
    return output_buffer
