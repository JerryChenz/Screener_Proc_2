import json
import sys
import tkinter as tk
from tkinter import messagebox
from datetime import datetime
import yfinance as yf
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch


def update_market_prices_prompt(stocks: list) -> list:
    """
    Displays a GUI message box asking the user whether to update market prices.
    If confirmed, fetches latest prices via yfinance for 'Great' category equities.
    Pads 3-digit HK tickers (e.g., 700.HK -> 0700.HK) to fix Yahoo Finance 404 errors.
    """
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)

    should_update = messagebox.askyesno(
        title="Market Price Update Confirmation",
        message="Would you like to fetch updated market prices for 'Great' category equities via Yahoo Finance before generating the PDF?"
    )
    root.destroy()

    if not should_update:
        print("User opted out of market price updates. Using prices from JSON file.")
        return stocks

    print("Fetching live market prices for 'Great' equities...")
    for stock in stocks:
        category = str(stock.get("asset_categorization", "")).strip().capitalize()
        if category == "Great":
            raw_ticker = str(stock.get("ticker", "")).strip()

            # Format HK tickers to ensure 4 digits (e.g., "700.HK" -> "0700.HK")
            yf_ticker = raw_ticker
            if raw_ticker.endswith(".HK"):
                code, suffix = raw_ticker.split(".")
                yf_ticker = f"{code.zfill(4)}.{suffix}"

            if yf_ticker:
                try:
                    ticker = yf.Ticker(yf_ticker)
                    info = ticker.info

                    # Fetch market price or previous close (~1 day delay acceptable)
                    live_price = info.get("currentPrice") or info.get("regularMarketPrice") or info.get("previousClose")

                    if live_price is None:
                        # Fallback using recent daily historical close
                        hist = ticker.history(period="5d")
                        if not hist.empty:
                            live_price = float(hist["Close"].iloc[-1])

                    if live_price is not None:
                        old_price = stock.get("current_market_price")
                        stock["current_market_price"] = round(float(live_price), 2)
                        print(f"Updated {raw_ticker} (via {yf_ticker}): {old_price} -> {stock['current_market_price']}")
                    else:
                        print(f"Notice: Could not retrieve live price for {raw_ticker}. Retaining JSON price.")
                except Exception as e:
                    print(f"Error fetching price for {raw_ticker} ({yf_ticker}): {e}")

    return stocks


def generate_stock_pdf(json_input_path: str, output_pdf_path: str = "stock_valuation_monitor.pdf"):
    # Load JSON data
    with open(json_input_path, 'r', encoding='utf-8') as f:
        data = json.load(f)

    stocks = data if isinstance(data, list) else [data]

    # Prompt user & update market prices for 'Great' category equities
    stocks = update_market_prices_prompt(stocks)

    # 1. Pre-calculate % difference between Current Price and Std Entry
    for stock in stocks:
        pt = stock.get("price_targets", {})
        std_entry = pt.get("standard_entry", 0.0)
        curr_price = stock.get("current_market_price", 0.0)

        if std_entry and std_entry > 0:
            diff_pct = ((curr_price - std_entry) / std_entry) * 100.0
        else:
            diff_pct = 0.0
        stock["_diff_pct"] = diff_pct

    # 2. Nested Sorting:
    # Primary: Category order ('Great' -> 'Good' -> 'Gruesome')
    # Secondary: % difference ascending (more negative / deeper dip first)
    category_order = {"Great": 1, "Good": 2, "Gruesome": 3}
    stocks.sort(
        key=lambda x: (
            category_order.get(x.get("asset_categorization", ""), 4),
            x["_diff_pct"]
        )
    )

    # Document Setup (A4 Landscape)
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
        fontSize=8,
        leading=10,
        textColor=colors.white,
        alignment=0
    )

    th_style_right = ParagraphStyle(
        'THRight',
        parent=styles['Normal'],
        fontName='Helvetica-Bold',
        fontSize=8,
        leading=10,
        textColor=colors.white,
        alignment=2
    )

    td_style_left = ParagraphStyle(
        'TDLeft',
        parent=styles['Normal'],
        fontName='Helvetica',
        fontSize=8.5,
        leading=11,
        textColor=colors.HexColor("#1E293B"),
        alignment=0
    )

    td_style_right = ParagraphStyle(
        'TDRight',
        parent=styles['Normal'],
        fontName='Helvetica',
        fontSize=8.5,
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

    # Header Section with Generation Timestamp
    gen_timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    header_data = [
        [
            Paragraph("Stock Price & Valuation Monitor", title_style),
            Paragraph(f"<b>Generated At:</b> {gen_timestamp}<br/><b>Total Coverage:</b> {len(stocks)} Equities", meta_style)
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

    # Table Headers
    table_data = [[
        Paragraph("Ticker", th_style_left),
        Paragraph("Company Name", th_style_left),
        Paragraph("Qual. Score", th_style_right),
        Paragraph("Category", th_style_left),
        Paragraph("CCY", th_style_left),
        Paragraph("Market Price", th_style_right),
        Paragraph("Std Entry", th_style_right),
        Paragraph("Vs Std Entry", th_style_right),
        Paragraph("Strong Buy", th_style_right),
        Paragraph("Std Exit", th_style_right),
        Paragraph("Strong Sell", th_style_right),
        Paragraph("Valuation Date", th_style_left),
    ]]

    # Populate table
    for item in stocks:
        pt = item.get("price_targets", {})

        # Quality Score formatted as integer percentage (no decimals)
        q_score = item.get("quality_score", 0.0)
        q_score_str = f"{round(q_score * 100)}%" if q_score <= 1.0 else f"{round(q_score)}%"

        diff_val = item["_diff_pct"]
        diff_str = f"{diff_val:+.2f}%"

        # Highlight negative/dip vs positive
        diff_color = "#15803D" if diff_val <= 0 else "#B91C1C"
        td_style_diff = ParagraphStyle(
            'TDDiff',
            parent=td_style_right,
            textColor=colors.HexColor(diff_color),
            fontName='Helvetica-Bold'
        )

        row = [
            Paragraph(str(item.get("ticker", "")), td_style_bold_left),
            Paragraph(str(item.get("company_name", "")), td_style_left),
            Paragraph(q_score_str, td_style_right),
            Paragraph(str(item.get("asset_categorization", "")), td_style_left),
            Paragraph(str(item.get("currency", "")), td_style_left),
            Paragraph(f"{item.get('current_market_price', 0.0):,.2f}", td_style_right),
            Paragraph(f"{pt.get('standard_entry', 0.0):,.2f}", td_style_right),
            Paragraph(diff_str, td_style_diff),
            Paragraph(f"{pt.get('strong_buy', 0.0):,.2f}", td_style_right),
            Paragraph(f"{pt.get('standard_exit', 0.0):,.2f}", td_style_right),
            Paragraph(f"{pt.get('strong_sell', 0.0):,.2f}", td_style_right),
            Paragraph(str(item.get("valuation_date", "")), td_style_left),
        ]
        table_data.append(row)

    col_widths = [
        0.70 * inch,  # Ticker
        1.70 * inch,  # Company Name
        0.70 * inch,  # Quality Score
        0.75 * inch,  # Category
        0.45 * inch,  # Currency
        0.80 * inch,  # Market Price
        0.75 * inch,  # Std Entry
        0.85 * inch,  # Vs Std Entry (%)
        0.75 * inch,  # Strong Buy
        0.75 * inch,  # Std Exit
        0.75 * inch,  # Strong Sell
        1.10 * inch   # Valuation Date Timestamp
    ]

    main_table = Table(table_data, colWidths=col_widths, repeatRows=1)

    ts = TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor("#0F172A")),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('TOPPADDING', (0, 0), (-1, -1), 5),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 5),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor("#E2E8F0")),
        ('LINEBELOW', (0, 0), (-1, 0), 1.5, colors.HexColor("#0F172A")),
    ])

    for i in range(1, len(table_data)):
        if i % 2 == 0:
            ts.add('BACKGROUND', (0, i), (-1, i), colors.HexColor("#F8FAFC"))

    main_table.setStyle(ts)
    story.append(main_table)

    doc.build(story)
    print(f"PDF successfully generated at: {output_pdf_path}")


if __name__ == "__main__":
    input_file = sys.argv[1] if len(sys.argv) > 1 else "ai_valuations.json"
    output_file = sys.argv[2] if len(sys.argv) > 2 else "stock_monitor.pdf"
    generate_stock_pdf(input_file, output_file)
