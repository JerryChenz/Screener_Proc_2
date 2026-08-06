import json
import sys
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch


def generate_stock_pdf(json_input_path: str, output_pdf_path: str = "stock_valuation_monitor.pdf"):
    # Load JSON data
    with open(json_input_path, 'r', encoding='utf-8') as f:
        data = json.load(f)

    # Support both single dict object or list of stock dicts
    stocks = data if isinstance(data, list) else [data]

    # Document Setup (A4 Landscape for optimal table width)
    doc = SimpleDocTemplate(
        output_pdf_path,
        pagesize=landscape(A4),
        leftMargin=36,
        rightMargin=36,
        topMargin=36,
        bottomMargin=36
    )

    styles = getSampleStyleSheet()

    # Custom Typography Styles
    title_style = ParagraphStyle(
        'DocTitle',
        parent=styles['Heading1'],
        fontName='Helvetica-Bold',
        fontSize=18,
        leading=22,
        textColor=colors.HexColor("#0F172A")
    )

    meta_style = ParagraphStyle(
        'MetaText',
        parent=styles['Normal'],
        fontName='Helvetica',
        fontSize=9,
        leading=13,
        alignment=2,
        textColor=colors.HexColor("#475569")
    )

    th_style_left = ParagraphStyle(
        'THLeft',
        parent=styles['Normal'],
        fontName='Helvetica-Bold',
        fontSize=8.5,
        leading=10,
        textColor=colors.white,
        alignment=0
    )

    th_style_right = ParagraphStyle(
        'THRight',
        parent=styles['Normal'],
        fontName='Helvetica-Bold',
        fontSize=8.5,
        leading=10,
        textColor=colors.white,
        alignment=2
    )

    td_style_left = ParagraphStyle(
        'TDLeft',
        parent=styles['Normal'],
        fontName='Helvetica',
        fontSize=9,
        leading=11,
        textColor=colors.HexColor("#1E293B"),
        alignment=0
    )

    td_style_right = ParagraphStyle(
        'TDRight',
        parent=styles['Normal'],
        fontName='Helvetica',
        fontSize=9,
        leading=11,
        textColor=colors.HexColor("#1E293B"),
        alignment=2
    )

    td_style_bold_left = ParagraphStyle(
        'TDBoldLeft',
        parent=td_style_left,
        fontName='Helvetica-Bold',
        textColor=colors.HexColor("#0F172A")
    )

    story = []

    # Header Section
    valuation_date = stocks[0].get('valuation_date', 'N/A') if stocks else 'N/A'
    header_data = [
        [
            Paragraph("Stock Price & Valuation Monitor", title_style),
            Paragraph(f"<b>Valuation Date:</b> {valuation_date}<br/><b>Total Coverage:</b> {len(stocks)} Equities",
                      meta_style)
        ]
    ]

    header_table = Table(header_data, colWidths=[6.0 * inch, 4.0 * inch])
    header_table.setStyle(TableStyle([
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 0),
        ('TOPPADDING', (0, 0), (-1, -1), 0),
    ]))
    story.append(header_table)
    story.append(Spacer(1, 15))

    # Table Column Headers
    table_data = [[
        Paragraph("Ticker", th_style_left),
        Paragraph("Company Name", th_style_left),
        Paragraph("Qual. Score", th_style_right),
        Paragraph("Category", th_style_left),
        Paragraph("CCY", th_style_left),
        Paragraph("Market Price", th_style_right),
        Paragraph("Strong Buy", th_style_right),
        Paragraph("Std Entry", th_style_right),
        Paragraph("Std Exit", th_style_right),
        Paragraph("Strong Sell", th_style_right),
    ]]

    # Map JSON rows
    for item in stocks:
        pt = item.get("price_targets", {})

        # Quality score formatting (percentage or decimal)
        q_score = item.get("quality_score", 0.0)
        q_score_str = f"{q_score * 100:.1f}%" if q_score <= 1.0 else f"{q_score:.2f}"

        row = [
            Paragraph(str(item.get("ticker", "")), td_style_bold_left),
            Paragraph(str(item.get("company_name", "")), td_style_left),
            Paragraph(q_score_str, td_style_right),
            Paragraph(str(item.get("asset_categorization", "")), td_style_left),
            Paragraph(str(item.get("currency", "")), td_style_left),
            Paragraph(f"{item.get('current_market_price', 0.0):,.2f}", td_style_right),
            Paragraph(f"{pt.get('strong_buy', 0.0):,.2f}", td_style_right),
            Paragraph(f"{pt.get('standard_entry', 0.0):,.2f}", td_style_right),
            Paragraph(f"{pt.get('standard_exit', 0.0):,.2f}", td_style_right),
            Paragraph(f"{pt.get('strong_sell', 0.0):,.2f}", td_style_right),
        ]
        table_data.append(row)

    # Column width distribution across landscape page
    col_widths = [
        0.8 * inch,  # Ticker
        2.1 * inch,  # Company Name
        0.85 * inch,  # Quality Score
        0.95 * inch,  # Categorization
        0.55 * inch,  # Currency
        0.95 * inch,  # Market Price
        0.95 * inch,  # Strong Buy
        0.95 * inch,  # Std Entry
        0.95 * inch,  # Std Exit
        0.95 * inch  # Strong Sell
    ]

    main_table = Table(table_data, colWidths=col_widths, repeatRows=1)

    # Professional Financial Table Styling
    ts = TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor("#0F172A")),  # Dark navy header
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('TOPPADDING', (0, 0), (-1, -1), 6),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor("#E2E8F0")),  # Soft grid border
        ('LINEBELOW', (0, 0), (-1, 0), 1.5, colors.HexColor("#0F172A")),
    ])

    # Alternating row background for enhanced readability
    for i in range(1, len(table_data)):
        if i % 2 == 0:
            ts.add('BACKGROUND', (0, i), (-1, i), colors.HexColor("#F8FAFC"))

    main_table.setStyle(ts)
    story.append(main_table)

    # Build document
    doc.build(story)
    print(f"PDF successfully generated at: {output_pdf_path}")


if __name__ == "__main__":
    input_file = sys.argv[1] if len(sys.argv) > 1 else "ai_valuations.json"
    output_file = sys.argv[2] if len(sys.argv) > 2 else "stock_monitor.pdf"
    generate_stock_pdf(input_file, output_file)
