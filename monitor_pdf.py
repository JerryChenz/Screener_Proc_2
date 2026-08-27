import json
import sys
import os
import tkinter as tk
from datetime import datetime
import yfinance as yf
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont


def register_chinese_font():
    """
    Cross-platform Chinese font registration.
    """
    font_candidates = []

    env_font = os.environ.get("CHINESE_FONT_PATH")
    if env_font and os.path.exists(env_font):
        font_candidates.append(env_font)

    if sys.platform.startswith("win"):
        win_fonts_dir = os.path.join(os.environ.get("SystemRoot", "C:\\Windows"), "Fonts")
        candidates_win = [
            "simhei.ttf",
            "msyh.ttc",
            "msyhbd.ttc",
            "simsun.ttc",
            "STSONG.TTF",
            "STKAITI.TTF",
        ]
        font_candidates.extend([os.path.join(win_fonts_dir, f) for f in candidates_win])

    elif sys.platform == "darwin":
        mac_fonts_dirs = [
            "/System/Library/Fonts",
            "/Library/Fonts",
            os.path.expanduser("~/Library/Fonts")
        ]
        candidates_mac = [
            "PingFang.ttc",
            "STHeiti Light.ttc",
            "Arial Unicode.ttf",
            "Hiragino Sans GB.ttf",
        ]
        for d in mac_fonts_dirs:
            for f in candidates_mac:
                font_candidates.append(os.path.join(d, f))

    else:
        linux_fonts_dirs = [
            "/usr/share/fonts/truetype/wqy",
            "/usr/share/fonts/truetype/arphic",
            "/usr/share/fonts/truetype/dejavu",
        ]
        candidates_linux = [
            "wqy-microhei.ttc",
            "uming.ttc",
            "DejaVuSans.ttf",
        ]
        for d in linux_fonts_dirs:
            for f in candidates_linux:
                font_candidates.append(os.path.join(d, f))

    existing_fonts = []
    for path in font_candidates:
        if os.path.exists(path) and path not in existing_fonts:
            existing_fonts.append(path)

    for font_path in existing_fonts:
        try:
            pdfmetrics.registerFont(TTFont('ChineseFont', font_path))
            print(f"Successfully registered Chinese font: {font_path}")
            return 'ChineseFont'
        except Exception as e:
            print(f"Failed to register font {font_path}: {e}")
            continue

    print("Warning: No Chinese font found. Chinese characters will display as blank.")
    return 'Helvetica'


class PriceUpdateDialog(tk.Tk):
    """
    Standalone Minimalist 3-Option Dialog Window.
    """

    def __init__(self):
        super().__init__()
        self.selected_option = "none"
        self.title("Market Data Sync")
        self.geometry("460x390")
        self.resizable(False, False)
        self.attributes("-topmost", True)

        self.bg_color = "#0F172A"
        self.card_bg = "#1E293B"
        self.card_hover = "#334155"
        self.text_main = "#F8FAFC"
        self.text_sub = "#94A3B8"

        self.configure(bg=self.bg_color)

        self.update_idletasks()
        x = (self.winfo_screenwidth() - 460) // 2
        y = (self.winfo_screenheight() - 390) // 2
        self.geometry(f"+{x}+{y}")

        self._build_ui()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    def _build_ui(self):
        header_frame = tk.Frame(self, bg=self.bg_color, padx=24, pady=20)
        header_frame.pack(fill="x")

        title = tk.Label(
            header_frame,
            text="Market Price Sync",
            font=("Segoe UI", 14, "bold"),
            bg=self.bg_color,
            fg=self.text_main
        )
        title.pack(anchor="w")

        subtitle = tk.Label(
            header_frame,
            text="Choose which asset tiers to update live via Yahoo Finance:",
            font=("Segoe UI", 9),
            bg=self.bg_color,
            fg=self.text_sub
        )
        subtitle.pack(anchor="w", pady=(4, 0))

        options_frame = tk.Frame(self, bg=self.bg_color, padx=24)
        options_frame.pack(fill="both", expand=True)

        options = [
            ("none", "Do Not Update", "Use current static prices from JSON"),
            ("great", "Update Great Companies", "Fetch live data for 'Great' tier equities only"),
            ("great_good", "Update Great & Good Companies", "Fetch live data for 'Great' and 'Good' tiers")
        ]

        for code, headline, sub in options:
            self._create_option_card(options_frame, code, headline, sub)

    def _create_option_card(self, parent, code, headline, sub):
        card = tk.Frame(
            parent,
            bg=self.card_bg,
            bd=1,
            relief="flat",
            cursor="hand2"
        )
        card.pack(fill="x", pady=6, ipady=10, ipadx=12)

        lbl_head = tk.Label(
            card,
            text=headline,
            font=("Segoe UI", 10, "bold"),
            bg=self.card_bg,
            fg=self.text_main,
            anchor="w"
        )
        lbl_head.pack(fill="x")

        lbl_sub = tk.Label(
            card,
            text=sub,
            font=("Segoe UI", 8),
            bg=self.card_bg,
            fg=self.text_sub,
            anchor="w"
        )
        lbl_sub.pack(fill="x")

        for widget in (card, lbl_head, lbl_sub):
            widget.bind("<Button-1>", lambda e, opt=code: self._select(opt))
            widget.bind("<Enter>", lambda e, c=card, h=lbl_head, s=lbl_sub: self._on_hover(c, h, s, True))
            widget.bind("<Leave>", lambda e, c=card, h=lbl_head, s=lbl_sub: self._on_hover(c, h, s, False))

    def _on_hover(self, card, head, sub, entering):
        bg = self.card_hover if entering else self.card_bg
        card.configure(bg=bg)
        head.configure(bg=bg)
        sub.configure(bg=bg)

    def _select(self, code):
        self.selected_option = code
        self.quit()

    def _on_close(self):
        self.selected_option = "none"
        self.quit()


def apply_quality_gate(stocks: list) -> list:
    """
    Enforces Quality Gate & Normalization under Option B (Pure Hurdle Architecture):
    - Normalizes Quality Score to decimal format.
    - Categorizes assets based on Quality Score thresholds.
    - Rejects assets below the Quality Floor (Q < 0.60 / Gruesome).
    """
    processed_stocks = []

    for item in stocks:
        record = json.loads(json.dumps(item))  # Deep copy

        # 1. Normalize Quality Score
        raw_q = record.get("quality_score", 0.0)
        q_score = raw_q / 100.0 if raw_q > 1.0 else raw_q
        record["quality_score"] = round(q_score, 4)

        # 2. Determine Category & Investable Status
        if q_score >= 0.80:
            category = "Great"
            status = "INVESTABLE"
        elif q_score >= 0.60:
            category = "Good"
            status = "INVESTABLE"
        else:
            category = "Gruesome"
            status = "REJECTED_QUALITY_FLOOR"

        record["asset_categorization"] = record.get("asset_categorization") or category
        record["valuation_status"] = status

        # 3. Enforce Quality Floor Gate (Nullify Targets)
        if status == "REJECTED_QUALITY_FLOOR":
            record["initial_entry_level"] = None
            record["fundamental_value"] = None
            # Backward compatibility clearing
            if "price_targets" in record:
                record["price_targets"] = {tier: None for tier in record.get("price_targets", {})}

        processed_stocks.append(record)

    return processed_stocks


def update_market_prices_prompt(stocks: list) -> list:
    """
    Displays modal dialog and fetches market data using yfinance fast_info.
    Updated to use 'contains' logic for asset categorization.
    """
    dialog = PriceUpdateDialog()
    dialog.mainloop()
    choice = dialog.selected_option
    dialog.destroy()

    if choice == "none":
        print("User opted out of market price updates. Using static JSON prices.")
        return stocks

    # Define target keywords based on choice
    target_keywords = ["great"] if choice == "great" else ["great", "good"]

    # Check if any keyword is contained in the lowercase categorization string
    to_update = [
        s for s in stocks
        if any(kw in str(s.get("asset_categorization", "")).strip().lower() for kw in target_keywords)
    ]

    if not to_update:
        print("No matching equities found for the selected update scope.")
        return stocks

    print(f"\n--- Fetching live prices for {len(to_update)} equities ---")

    for idx, stock in enumerate(to_update, 1):
        raw_ticker = str(stock.get("ticker", "")).strip()

        yf_ticker = raw_ticker
        if raw_ticker.endswith(".HK"):
            code, suffix = raw_ticker.split(".")
            yf_ticker = f"{code.zfill(4)}.{suffix}"

        if not yf_ticker:
            continue

        print(f"[{idx}/{len(to_update)}] Fetching {raw_ticker} ({yf_ticker})... ", end="", flush=True)

        try:
            ticker = yf.Ticker(yf_ticker)
            live_price = None

            try:
                fast = ticker.fast_info
                live_price = fast.get("lastPrice") or fast.get("previousClose")
            except Exception:
                pass

            if live_price is None or str(live_price) == "nan":
                hist = ticker.history(period="5d", timeout=5)
                if not hist.empty:
                    live_price = float(hist["Close"].iloc[-1])

            if live_price is not None and str(live_price) != "nan":
                old_price = stock.get("current_market_price")
                stock["current_market_price"] = round(float(live_price), 2)
                print(f"Updated: {old_price} -> {stock['current_market_price']}")
            else:
                print("Could not retrieve price. Retaining JSON price.")

        except Exception as e:
            print(f"Error: {e}")

    print("--- Market data sync complete ---\n")
    return stocks


def generate_stock_pdf(json_input_path: str, output_pdf_path: str = "stock_valuation_monitor.pdf"):
    with open(json_input_path, 'r', encoding='utf-8') as f:
        data = json.load(f)

    raw_stocks = data if isinstance(data, list) else [data]

    # Step 1: Normalize quality scores & enforce Quality Floor
    stocks = apply_quality_gate(raw_stocks)

    # Step 2: Prompt user & update market prices
    stocks = update_market_prices_prompt(stocks)

    # Step 3: Backward compatibility and % difference calc vs Entry Level
    for stock in stocks:
        # Fallback to standard_entry if initial_entry_level isn't generated yet
        entry_level = stock.get("initial_entry_level")
        if entry_level is None:
            pt = stock.get("price_targets", {})
            entry_level = pt.get("standard_entry")

        curr_price = stock.get("current_market_price", 0.0)

        if entry_level and entry_level > 0 and stock.get("valuation_status") != "REJECTED_QUALITY_FLOOR":
            diff_pct = ((curr_price - entry_level) / entry_level) * 100.0
        else:
            diff_pct = 9999.0  # Sort rejected assets to bottom

        stock["_entry_level"] = entry_level
        stock["_diff_pct"] = diff_pct

    # Helpers for Category Logic
    def get_sort_order(category_str):
        """Helper to determine sort priority using 'contains' logic."""
        cat_lower = str(category_str).lower()
        if "great" in cat_lower: return 1
        if "good" in cat_lower: return 2
        if "gruesome" in cat_lower: return 3
        return 4

    def get_clean_category(category_str):
        """Helper to force category strings into strict 'Great', 'Good', or 'Gruesome'."""
        cat_lower = str(category_str).lower()
        if "great" in cat_lower: return "Great"
        if "good" in cat_lower: return "Good"
        if "gruesome" in cat_lower: return "Gruesome"
        return str(category_str).title()  # Fallback

    # Step 4: Sorting (Category Order -> % Dip)
    stocks.sort(
        key=lambda x: (
            get_sort_order(x.get("asset_categorization", "")),
            x["_diff_pct"]
        )
    )

    doc = SimpleDocTemplate(
        output_pdf_path,
        pagesize=landscape(A4),
        leftMargin=36,
        rightMargin=36,
        topMargin=36,
        bottomMargin=36
    )

    styles = getSampleStyleSheet()
    chinese_font = register_chinese_font()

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
        fontName=chinese_font,
        fontSize=8.5,
        leading=11,
        textColor=colors.HexColor("#1E293B"),
        alignment=0
    )

    td_style_right = ParagraphStyle(
        'TDRight',
        parent=styles['Normal'],
        fontName=chinese_font,
        fontSize=8.5,
        leading=11,
        textColor=colors.HexColor("#1E293B"),
        alignment=2
    )

    td_style_bold_left = ParagraphStyle(
        'TDBoldLeft',
        parent=td_style_left,
        fontName=chinese_font,
        textColor=colors.HexColor("#0F172A")
    )

    story = []

    # Header Section
    gen_timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    header_data = [
        [
            Paragraph("Fundamental Value & Entry Level Monitor", title_style),
            Paragraph(f"<b>Generated At:</b> {gen_timestamp}<br/><b>Total Coverage:</b> {len(stocks)} Equities",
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

    # Table Headers
    table_data = [[
        Paragraph("Ticker", th_style_left),
        Paragraph("Company Name", th_style_left),
        Paragraph("Qual. Score", th_style_right),
        Paragraph("Category", th_style_left),
        Paragraph("CCY", th_style_left),
        Paragraph("Market Price", th_style_right),
        Paragraph("Impl Yield", th_style_right),
        Paragraph("Fund. Value", th_style_right),
        Paragraph("Tgt Yield", th_style_right),
        Paragraph("Entry Level", th_style_right),
        Paragraph("Vs Entry Level", th_style_right),
        Paragraph("Valuation Date", th_style_left),
    ]]

    # Populate table
    for item in stocks:
        status = item.get("valuation_status", "INVESTABLE")

        q_score = item.get("quality_score", 0.0)
        q_score_str = f"{round(q_score * 100)}%"

        diff_val = item["_diff_pct"]
        entry_level = item["_entry_level"]

        if status == "REJECTED_QUALITY_FLOOR" or diff_val == 9999.0:
            diff_str = "REJECTED"
            diff_color = "#64748B"
        else:
            diff_str = f"{diff_val:+.2f}%"
            diff_color = "#15803D" if diff_val <= 0 else "#B91C1C"

        td_style_diff = ParagraphStyle(
            'TDDiff',
            parent=td_style_right,
            textColor=colors.HexColor(diff_color),
            fontName=chinese_font,
            fontSize=8.5,
            leading=11,
            alignment=2
        )

        def fmt_target(val):
            return f"{val:,.2f}" if isinstance(val, (int, float)) and val > 0 else "N/A"

        def fmt_yield(val):
            if isinstance(val, (int, float)):
                if -1.0 < val < 1.0:
                    return f"{val * 100:.2f}%"
                return f"{val:.2f}%"
            return "N/A"

        currency = item.get("market_currency") or item.get("currency", "")
        fundamental_value = item.get("fundamental_target_value_year3") or item.get("fundamental_value")

        # Apply the cleaner function here before pushing it to the table row
        clean_category = get_clean_category(item.get("asset_categorization", ""))

        row = [
            Paragraph(str(item.get("ticker", "")), td_style_bold_left),
            Paragraph(str(item.get("company_name", "")), td_style_left),
            Paragraph(q_score_str, td_style_right),
            Paragraph(clean_category, td_style_left),
            Paragraph(str(currency), td_style_left),
            Paragraph(f"{item.get('current_market_price', 0.0):,.2f}", td_style_right),
            Paragraph(fmt_yield(item.get('market_implied_terminal_yield')), td_style_right),
            Paragraph(fmt_target(fundamental_value), td_style_right),
            Paragraph(fmt_yield(item.get('target_terminal_yield')), td_style_right),
            Paragraph(fmt_target(entry_level), td_style_right),
            Paragraph(diff_str, td_style_diff),
            Paragraph(str(item.get("valuation_date", "")), td_style_left),
        ]
        table_data.append(row)

    col_widths = [
        0.70 * inch,  # Ticker
        1.60 * inch,  # Company Name
        0.65 * inch,  # Qual. Score
        0.75 * inch,  # Category
        0.45 * inch,  # CCY
        0.80 * inch,  # Market Price
        0.75 * inch,  # Impl Yield
        0.80 * inch,  # Fund. Value
        0.75 * inch,  # Tgt Yield
        0.80 * inch,  # Entry Level
        0.85 * inch,  # Vs Entry Level
        0.95 * inch  # Val. Date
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
