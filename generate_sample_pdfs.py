#!/usr/bin/env python3
"""
Sample PDF generator for testing the Order Processor.
Creates sample invoice PDFs with various formats for demo mode testing.
"""

from pathlib import Path


def create_sample_invoice_1(output_path: str):
    """Create a simple text-based invoice PDF."""
    from reportlab.lib.pagesizes import letter
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib import colors
    from reportlab.lib.units import inch
    
    doc = SimpleDocTemplate(output_path, pagesize=letter)
    styles = getSampleStyleSheet()
    
    # Custom styles
    title_style = ParagraphStyle(
        'CustomTitle',
        parent=styles['Heading1'],
        fontSize=18,
        textColor=colors.HexColor('#1a1a1a'),
        spaceAfter=30
    )
    
    content = []
    
    # Header
    content.append(Paragraph("ACME Corporation", title_style))
    content.append(Paragraph("123 Business Street, Suite 100", styles['Normal']))
    content.append(Paragraph("New York, NY 10001", styles['Normal']))
    content.append(Paragraph("Phone: (555) 123-4567", styles['Normal']))
    content.append(Spacer(1, 0.3*inch))
    
    # Invoice details
    content.append(Paragraph("<b>INVOICE</b>", styles['Heading2']))
    content.append(Paragraph("Invoice #: INV-2024-001", styles['Normal']))
    content.append(Paragraph("Date: 01/15/2024", styles['Normal']))
    content.append(Paragraph("Due Date: 02/15/2024", styles['Normal']))
    content.append(Spacer(1, 0.3*inch))
    
    # Bill To
    content.append(Paragraph("<b>Bill To:</b>", styles['Normal']))
    content.append(Paragraph("Customer Name", styles['Normal']))
    content.append(Paragraph("456 Client Avenue", styles['Normal']))
    content.append(Paragraph("Los Angeles, CA 90001", styles['Normal']))
    content.append(Spacer(1, 0.3*inch))
    
    # Line items table
    data = [
        ['Item', 'Description', 'Qty', 'Unit Price', 'Total'],
        ['WIDGET-001', 'Premium Widget', '5', '$25.00', '$125.00'],
        ['GADGET-002', 'Standard Gadget', '3', '$45.00', '$135.00'],
        ['TOOL-003', 'Professional Tool Set', '2', '$75.00', '$150.00'],
        ['', '', '', 'Subtotal:', '$410.00'],
        ['', '', '', 'Tax (8%):', '$32.80'],
        ['', '', '', '<b>Total:</b>', '<b>$442.80</b>'],
    ]
    
    table = Table(data, colWidths=[1*inch, 2*inch, 0.7*inch, 1.2*inch, 1.2*inch])
    table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.grey),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 10),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
        ('BACKGROUND', (0, 1), (-1, 3), colors.beige),
        ('GRID', (0, 0), (-1, -1), 1, colors.black),
        ('FONTNAME', (-2, -1), (-1, -1), 'Helvetica-Bold'),
        ('FONTSIZE', (-2, -1), (-1, -1), 11),
    ]))
    
    content.append(table)
    content.append(Spacer(1, 0.5*inch))
    
    # Footer
    content.append(Paragraph("Thank you for your business!", styles['Normal']))
    content.append(Paragraph("Payment due within 30 days.", styles['Normal']))
    
    doc.build(content)
    print(f"Created: {output_path}")


def create_sample_invoice_2(output_path: str):
    """Create a different style invoice PDF."""
    from reportlab.lib.pagesizes import letter
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.lib import colors
    from reportlab.lib.units import inch
    
    doc = SimpleDocTemplate(output_path, pagesize=letter)
    styles = getSampleStyleSheet()
    
    content = []
    
    # Header with different layout
    content.append(Paragraph("<b>TECH SOLUTIONS LLC</b>", styles['Heading1']))
    content.append(Spacer(1, 0.2*inch))
    
    # Invoice info on right side simulation
    content.append(Paragraph("Order Confirmation", styles['Heading2']))
    content.append(Paragraph("Order #: PO-2024-5678", styles['Normal']))
    content.append(Paragraph("Date: 01/20/2024", styles['Normal']))
    content.append(Spacer(1, 0.3*inch))
    
    # Vendor info
    content.append(Paragraph("From:", styles['Normal']))
    content.append(Paragraph("Tech Solutions LLC", styles['Normal']))
    content.append(Paragraph("789 Innovation Drive", styles['Normal']))
    content.append(Paragraph("San Francisco, CA 94102", styles['Normal']))
    content.append(Spacer(1, 0.3*inch))
    
    # Items table
    data = [
        ['Product', 'Quantity', 'Price', 'Amount'],
        ['Software License - Enterprise', '10', '$199.00', '$1,990.00'],
        ['Support Package - Annual', '10', '$50.00', '$500.00'],
        ['Training Sessions', '5', '$150.00', '$750.00'],
        ['Implementation Services', '20', '$125.00', '$2,500.00'],
    ]
    
    table = Table(data, colWidths=[2.5*inch, 1*inch, 1.2*inch, 1.5*inch])
    table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.darkblue),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
        ('ALIGN', (1, 0), (-1, -1), 'RIGHT'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
    ]))
    
    content.append(table)
    content.append(Spacer(1, 0.2*inch))
    
    # Total section
    total_data = [['Grand Total:', '$5,740.00']]
    total_table = Table(total_data, colWidths=[4*inch, 2*inch])
    total_table.setStyle(TableStyle([
        ('ALIGN', (0, 0), (-1, -1), 'RIGHT'),
        ('FONTNAME', (0, 0), (-1, -1), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 12),
        ('BACKGROUND', (0, 0), (-1, 0), colors.lightgrey),
    ]))
    content.append(total_table)
    
    doc.build(content)
    print(f"Created: {output_path}")


def create_sample_invoice_3(output_path: str):
    """Create a simple receipt-style invoice."""
    from reportlab.lib.pagesizes import letter
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.lib import colors
    from reportlab.lib.units import inch
    
    doc = SimpleDocTemplate(output_path, pagesize=letter)
    styles = getSampleStyleSheet()
    
    content = []
    
    # Simple receipt format
    content.append(Paragraph("<b>GLOBAL SUPPLIES INC.</b>", styles['Heading1']))
    content.append(Paragraph("Receipt / Invoice", styles['Heading3']))
    content.append(Spacer(1, 0.2*inch))
    
    content.append(Paragraph("Invoice Number: BILL-2024-999", styles['Normal']))
    content.append(Paragraph("Date: 01/25/2024", styles['Normal']))
    content.append(Spacer(1, 0.3*inch))
    
    # Simple item list
    items_text = """
    <b>Items Purchased:</b><br/>
    <br/>
    Office Supplies Pack x 3 @ $35.00 = $105.00<br/>
    Printer Paper (Case) x 2 @ $45.00 = $90.00<br/>
    Ink Cartridges x 5 @ $28.00 = $140.00<br/>
    Desk Organizer x 1 @ $55.00 = $55.00<br/>
    <br/>
    --------------------------------<br/>
    <b>Total Amount Due: $390.00</b><br/>
    """
    
    content.append(Paragraph(items_text, styles['Normal']))
    content.append(Spacer(1, 0.3*inch))
    
    content.append(Paragraph("Payment Method: Credit Card", styles['Normal']))
    content.append(Paragraph("Status: PAID", styles['Normal']))
    
    doc.build(content)
    print(f"Created: {output_path}")


def main():
    """Generate all sample invoices."""
    try:
        from reportlab.lib.pagesizes import letter
    except ImportError:
        print("Installing reportlab for PDF generation...")
        import subprocess
        subprocess.check_call([sys.executable, "-m", "pip", "install", "reportlab"])
    
    sample_dir = Path(__file__).parent / 'sample_pdfs'
    sample_dir.mkdir(exist_ok=True)
    
    print("Generating sample invoice PDFs...")
    
    create_sample_invoice_1(str(sample_dir / 'invoice_acme_001.pdf'))
    create_sample_invoice_2(str(sample_dir / 'order_techsolutions_5678.pdf'))
    create_sample_invoice_3(str(sample_dir / 'bill_globalsupplies_999.pdf'))
    
    print(f"\n✅ Created 3 sample PDFs in {sample_dir}/")
    print("\nRun the processor in demo mode with:")
    print("  python main.py --demo")


if __name__ == '__main__':
    import sys
    main()
