import sys
from datetime import datetime
import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import parse_xml, OxmlElement
from docx.oxml.ns import nsdecls, qn

# ==========================================
# PALETTE CONSTANTS & TYPOGRAPHY CONFIG
# ==========================================
COLOR_PRIMARY_HEX = "102C57"  # Deep Navy
COLOR_SECONDARY_HEX = "35598E"  # Slate Blue
COLOR_BODY_HEX = "282828"  # Charcoal Body Text
COLOR_BG_LIGHT_HEX = "F4F6F9"  # Light Grey Background
COLOR_ZEBRA_HEX = "F9FAFB"  # Zebra Row Striping
COLOR_BORDER_HEX = "D1D5DB"  # Soft Grey Table Border
COLOR_CALLOUT_BG_HEX = "F0F4F8"  # Callout Shading
COLOR_WHITE_HEX = "FFFFFF"  # Pure White

RGB_PRIMARY = RGBColor(16, 44, 87)
RGB_SECONDARY = RGBColor(53, 89, 142)
RGB_BODY = RGBColor(40, 40, 40)
RGB_WHITE = RGBColor(255, 255, 255)

FONT_FAMILY = "Arial"


# ==========================================
# HELPER FUNCTIONS FOR STYLING & XML ENFORCEMENT
# ==========================================
def set_font(run, name=FONT_FAMILY, size_pt=10, color=RGB_BODY, bold=False, italic=False):
    run.font.name = name
    run.font.size = Pt(size_pt)
    run.font.color.rgb = color
    run.bold = bold
    run.italic = italic


def add_p(doc, text="", align=WD_ALIGN_PARAGRAPH.LEFT, space_before=0, space_after=4, line_spacing=1.15):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = line_spacing
    if text:
        run = p.add_run(text)
        set_font(run, size_pt=10, color=RGB_BODY)
    return p


def add_h1(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    set_font(run, size_pt=15, color=RGB_PRIMARY, bold=True)

    # Add bottom border under Heading 1 for executive hierarchy
    pPr = p._p.get_or_add_pPr()
    pbdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="4" w:color="{COLOR_PRIMARY_HEX}"/></w:pBdr>')
    pPr.append(pbdr)
    return p


def add_h2(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    set_font(run, size_pt=12.5, color=RGB_SECONDARY, bold=True)
    return p


def add_h3(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    set_font(run, size_pt=10.5, color=RGB_PRIMARY, bold=True)
    return p


def set_cell_background(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=100, bottom=100, left=120, right=120):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = parse_xml(
        f'<w:tcMar {nsdecls("w")}><w:top w:w="{top}" w:type="dxa"/><w:bottom w:w="{bottom}" w:type="dxa"/><w:left w:w="{left}" w:type="dxa"/><w:right w:w="{right}" w:type="dxa"/></w:tcMar>')
    tcPr.append(tcMar)


def set_table_borders(table, hex_color=COLOR_BORDER_HEX):
    tblPr = table._tbl.tblPr
    borders = parse_xml(f'''
        <w:tblBorders {nsdecls("w")}>
            <w:top w:val="single" w:sz="4" w:space="0" w:color="{hex_color}"/>
            <w:bottom w:val="single" w:sz="4" w:space="0" w:color="{hex_color}"/>
            <w:left w:val="none"/>
            <w:right w:val="none"/>
            <w:insideH w:val="single" w:sz="4" w:space="0" w:color="{hex_color}"/>
            <w:insideV w:val="none"/>
        </w:tblBorders>
    ''')
    tblPr.append(borders)


def format_table(table, col_widths, alignments):
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(table)

    # Enable header row repetition & row cantSplit
    for i, row in enumerate(table.rows):
        trPr = row._tr.get_or_add_trPr()
        trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        if i == 0:
            trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))

        for j, cell in enumerate(row.cells):
            cell.width = Inches(col_widths[j])
            set_cell_margins(cell, top=100, bottom=100, left=120, right=120)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

            # Format text alignment
            p = cell.paragraphs[0]
            p.alignment = alignments[j]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)

            # Formatting runs
            for run in p.runs:
                if i == 0:
                    set_font(run, size_pt=9, color=RGB_WHITE, bold=True)
                else:
                    set_font(run, size_pt=9, color=RGB_BODY, bold=False)

            # Background Shading
            if i == 0:
                set_cell_background(cell, COLOR_PRIMARY_HEX)
            elif i % 2 == 1:
                set_cell_background(cell, COLOR_WHITE_HEX)
            else:
                set_cell_background(cell, COLOR_ZEBRA_HEX)


def add_callout_box(doc, title, text):
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = table.cell(0, 0)
    cell.width = Inches(6.9)

    set_cell_background(cell, COLOR_CALLOUT_BG_HEX)
    set_cell_margins(cell, top=140, bottom=140, left=160, right=140)

    # Custom left thick border only
    tcPr = cell._tc.get_or_add_tcPr()
    borders = parse_xml(f'''
        <w:tcBorders {nsdecls("w")}>
            <w:top w:val="none"/>
            <w:left w:val="single" w:sz="24" w:space="0" w:color="{COLOR_PRIMARY_HEX}"/>
            <w:bottom w:val="none"/>
            <w:right w:val="none"/>
        </w:tcBorders>
    ''')
    tcPr.append(borders)

    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(4)
    r_title = p.add_run(f"EXECUTIVE SUMMARY & AUDIT VERDICT: {title.upper()}\n")
    set_font(r_title, size_pt=10.5, color=RGB_PRIMARY, bold=True)

    r_text = p.add_run(text)
    set_font(r_text, size_pt=9.5, color=RGB_BODY, bold=False)

    # Add spacing paragraph after callout table
    p_after = doc.add_paragraph()
    p_after.paragraph_format.space_before = Pt(0)
    p_after.paragraph_format.space_after = Pt(4)


# ==========================================
# MAIN REPORT BUILDER
# ==========================================
def build_report(output_filename="9633.HK_Equity_Research_Report.docx"):
    doc = Document()

    # Page Setup: 0.8 inch margins on all sides
    for section in doc.sections:
        section.top_margin = Inches(0.8)
        section.bottom_margin = Inches(0.8)
        section.left_margin = Inches(0.8)
        section.right_margin = Inches(0.8)

    # Document Title
    p_title = doc.add_paragraph()
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(2)
    r_title = p_title.add_run("INSTITUTIONAL EQUITY RESEARCH REPORT")
    set_font(r_title, size_pt=22, color=RGB_PRIMARY, bold=True)

    # Subtitle / Ticker Line
    p_sub = doc.add_paragraph()
    p_sub.paragraph_format.space_before = Pt(0)
    p_sub.paragraph_format.space_after = Pt(10)
    r_sub = p_sub.add_run(
        "Nongfu Spring Co., Ltd. (9633.HK) — Comprehensive Business Architecture & Intrinsic Valuation Audit")
    set_font(r_sub, size_pt=11, color=RGB_SECONDARY, bold=True)

    # Meta Box Header Table (2x2)
    meta_table = doc.add_table(rows=2, cols=2)
    meta_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    meta_widths = [3.45, 3.45]

    meta_data = [
        [
            "Target Entity: Nongfu Spring Co., Ltd. (9633.HK)\nSector: Consumer Non-Cyclical / Ready-To-Drink (RTD) Beverages",
            f"Report Timestamp: {datetime.get_or_add_system_time().strftime('%Y-%m-%d %H:%M UTC') if hasattr(datetime, 'get_or_add_system_time') else '2026-08-06 12:00 UTC'}\nCoverage Scope: FY2023 - FY2025 Full Forensic Audit"
        ],
        [
            "Quality Score: 75.00% (Asset Categorization: GOOD)\nPrimary Moat Vector: Low-Cost Producer (In-Situ Natural Source Scale)",
            "Financial Fortitude: Net Cash RMB 22.08B | ROE: 40.9%\nIntrinsic Entry Floor: HKD 14.27 (Standard Entry Target)"
        ]
    ]

    for row_idx, row in enumerate(meta_table.rows):
        for col_idx, cell in enumerate(row.cells):
            cell.width = Inches(meta_widths[col_idx])
            set_cell_background(cell, COLOR_BG_LIGHT_HEX)
            set_cell_margins(cell, top=80, bottom=80, left=100, right=100)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.15
            run = p.add_run(meta_data[row_idx][col_idx])
            set_font(run, size_pt=8.5, color=RGB_BODY, bold=False)

    set_table_borders(meta_table)

    p_spacer = doc.add_paragraph()
    p_spacer.paragraph_format.space_before = Pt(0)
    p_spacer.paragraph_format.space_after = Pt(6)

    # Executive Callout
    add_callout_box(doc, "STRUCTURAL ADVANTAGE & VALUATION DISCONNECT",
                    "Nongfu Spring Co., Ltd. operates as China's premier non-alcoholic beverage enterprise, possessing an irreproducible network of 16 natural water concessions and an eliteLog-6 cold-aseptic packaging infrastructure. This operational architecture drives industry-leading gross profit margins of 60.5% and a self-funding negative working capital cycle (-45.6 days CCC). However, our absolute intrinsic valuation framework indicates that at the current market price of HKD 43.78, the stock trades at an implied trailing Owner's Earnings yield of just 4.22% (a negative -14.2% expected 3-year IRR), placing market pricing significantly above our Standard Entry Action Target of HKD 14.27. Investors are advised to maintain a disciplined hold or trim posture until market pricing realigns with fundamental cash flow yield hurdles.")

    # MODULE 1
    add_h1(doc, "MODULE 1: Business Model & Operational Architecture")
    add_h2(doc, "1.1 Core Product & Service Lineup")
    add_p(doc,
          "Nongfu Spring Co., Ltd. operates an integrated, multi-category non-alcoholic ready-to-drink (RTD) portfolio built around natural water sourcing, proprietary extraction technologies, and high-speed cold-aseptic packaging systems. The business engine is partitioned into five distinct core operational divisions:")

    p_b1 = add_p(doc, "• Packaged Drinking Water: ")
    p_b1.runs[0].bold = True
    p_b1.add_run(
        "The foundational high-volume engine anchored by natural drinking water sourced from 16 state-sanctioned natural water sources across China (e.g., Lake Qiandao, Mount Changbai, Wuyi Mountain, Xizang Nyainqêntanglha). Product lines encompass signature red-cap natural water, green-cap purified water, natural mineral water for infants, glass-bottled natural mineral water, and large-format culinary/home consumption water (1.5L–12L).")

    p_b2 = add_p(doc, "• Tea Beverage Products: ")
    p_b2.runs[0].bold = True
    p_b2.add_run(
        "High-growth, sugar-free and RTD tea series dominated by Oriental Leaf (东方树叶) and Tea Totem (茶π). Oriental Leaf utilizes proprietary Log-6 cold-aseptic sterilization lines to preserve natural tea color, polyphenols, and aroma without chemical preservatives.")

    p_b3 = add_p(doc, "• Functional Beverage Products: ")
    p_b3.runs[0].bold = True
    p_b3.add_run(
        "Isotonic sports drinks and electrolyte hydration solutions marketed under Scream (尖叫) and Victory Vitamin Water (力量帝维他命水), catering to active lifestyle and fitness consumer segments.")

    p_b4 = add_p(doc, "• Juice Beverage Products: ")
    p_b4.runs[0].bold = True
    p_b4.add_run(
        "Cold-chain and room-temperature 100% natural juices, led by NFC (Not-From-Concentrate) juices using ultra-high pressure (UHP) processing and Farmer's Orchard (农夫果园) blended juice series.")

    p_b5 = add_p(doc, "• Other Products: ")
    p_b5.runs[0].bold = True
    p_b5.add_run(
        "Specialty niche categories including Tan Yu (炭䔵) RTD specialty coffee, carbonated soda water, and premium agricultural produce (17.5° oranges and apples).")

    add_h2(doc, "1.2 Revenue Mix & Strategic Division Performance")
    add_p(doc,
          "According to full-year FY2025 audited financial disclosures, total consolidated revenue expanded by +22.5% YoY to RMB 52,553 million, driven by the rapid scaling of the sugar-free tea segment:")

    # Table 1: Revenue Mix
    t1 = doc.add_table(rows=6, cols=5)
    t1_widths = [2.2, 1.2, 1.1, 1.2, 1.2]
    t1_align = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                WD_ALIGN_PARAGRAPH.RIGHT]

    t1_headers = ["Product Division", "FY2025 Rev (RMB M)", "% of Total Rev", "FY2024 Rev (RMB M)", "YoY Growth (%)"]
    for idx, text in enumerate(t1_headers):
        t1.cell(0, idx).paragraphs[0].add_run(text)

    t1_rows = [
        ["Tea Beverage Products", "21,596", "41.1%", "16,745", "+29.0%"],
        ["Packaged Drinking Water", "18,709", "35.6%", "15,952", "+17.3%"],
        ["Functional Beverage Products", "5,762", "11.0%", "4,932", "+16.8%"],
        ["Juice Beverage Products", "5,176", "9.8%", "4,085", "+26.7%"],
        ["Other Products", "1,309", "2.5%", "1,182", "+10.7%"]
    ]
    for row_idx, row_data in enumerate(t1_rows):
        for col_idx, text in enumerate(row_data):
            t1.cell(row_idx + 1, col_idx).paragraphs[0].add_run(text)

    format_table(t1, t1_widths, t1_align)

    add_h2(doc, "1.3 Economic Utility & Customer Pain Points Solved")
    add_p(doc,
          "Nongfu Spring resolves several critical macro and operational bottlenecks across China's beverage consumption market:")
    add_p(doc,
          "1. Health & Clean-Label Shift: Resolves the accelerating consumer demand for zero-sugar, zero-additive beverages. By deploying Log-6 aseptic filling, Oriental Leaf eliminates artificial preservatives while maintaining room-temperature shelf stability for over 12 months.")
    add_p(doc,
          "2. Water Quality & Contamination Anxiety: Solves municipal tap water quality mistrust in Tier 1–Tier 5 cities. By supplying natural spring water containing natural minerals (calcium, magnesium, potassium) directly from protected sources, Nongfu Spring offers a trusted alternative to reverse-osmosis tap water.")
    add_p(doc,
          "3. Logistics Freight Bottleneck in Bulk Liquids: Heavy liquid distribution carries razor-thin margins under 300–500 km freight constraints. Nongfu Spring's network of 16 distributed water sources across Eastern, Northern, Southern, Southwestern, and Northwestern China dramatically shrinks average transport radius and freight cost per bottle relative to centralized competitors.")

    # MODULE 2
    add_h1(doc, "MODULE 2: Industry Architecture & Value Chain")
    add_h2(doc, "2.1 TAM & Sector Growth Vectors")
    add_p(doc,
          "China's packaged drinking water market represents a RMB 230–270 billion (~$33B–$38B) addressable market expanding at a 6.7%–7.5% CAGR, underpinned by rising per capita health awareness and urbanization. Concurrently, the ready-to-drink (RTD) tea market represents a RMB 160 billion (~$22.5B) sector, where the sugar-free RTD tea sub-segment serves as the primary structural growth driver, compounding at an annualized rate exceeding +18.0%.")

    add_h2(doc, "2.2 Value Chain Profit Pool Mapping")
    add_p(doc,
          "The beverage industry value chain exhibits extreme divergence between low-margin commoditized processing nodes ('Valleys') and high-margin, asset-protected control points ('Mountains'):")

    # Table 2: Value Chain Mapping
    t2 = doc.add_table(rows=5, cols=4)
    t2_widths = [1.5, 1.8, 1.8, 1.8]
    t2_align = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT]

    t2_headers = ["Value Chain Node", "Key Operational Activities", "Profitability Profile",
                  "Control Point Classification"]
    for idx, text in enumerate(t2_headers):
        t2.cell(0, idx).paragraphs[0].add_run(text)

    t2_rows = [
        ["Upstream Extraction", "Natural source licensing, raw PET procurement",
         "High Gross Margins (60%+) once capitalized", "MOUNTAIN (Resource Scarcity)"],
        ["In-Situ Bottling", "High-speed blow-fill-cap, Log-6 aseptic filling",
         "Capital intensive; economies of scale key", "MOUNTAIN (Moat Protection)"],
        ["Primary Freight Logistics", "Transport from source to regional depots (3PL)",
         "Thin margins; highly sensitive to diesel/freight", "VALLEY (Cost Drain)"],
        ["Distributor POS Network", "2M+ traditional retail terminals, C-stores, vending",
         "Compressed margins; channel slotting fees", "VALLEY (Distribution Drag)"]
    ]
    for row_idx, row_data in enumerate(t2_rows):
        for col_idx, text in enumerate(row_data):
            t2.cell(row_idx + 1, col_idx).paragraphs[0].add_run(text)

    format_table(t2, t2_widths, t2_align)

    add_h2(doc, "2.3 Market Share & Competitive Matrix")
    add_p(doc,
          "Nongfu Spring maintains market leadership across both packaged water and sugar-free RTD tea categories:")

    # Table 3: Market Share
    t3 = doc.add_table(rows=6, cols=4)
    t3_widths = [1.8, 2.2, 1.4, 1.5]
    t3_align = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    t3_headers = ["Market Segment", "Competitor Entity / Brand", "Estimated Market Share (%)",
                  "Strategic Positioning Profile"]
    for idx, text in enumerate(t3_headers):
        t3.cell(0, idx).paragraphs[0].add_run(text)

    t3_rows = [
        ["Packaged Water", "Nongfu Spring (9633.HK)", "29.8%", "Dominant Natural Water Leader"],
        ["Packaged Water", "CR Beverage (C'estbon / 2460.HK)", "21.5%", "Purified Tap Water Leader"],
        ["Packaged Water", "Ganten (景田)", "9.0%", "Mineral Water Specialist"],
        ["Sugar-Free RTD Tea", "Nongfu Spring (Oriental Leaf)", "70.0%+", "Clean-Label Category Dominator"],
        ["Sugar-Free RTD Tea", "Suntory (三得利)", "12.0%", "Urban Convenience Challenger"]
    ]
    for row_idx, row_data in enumerate(t3_rows):
        for col_idx, text in enumerate(row_data):
            t3.cell(row_idx + 1, col_idx).paragraphs[0].add_run(text)

    format_table(t3, t3_widths, t3_align)

    # MODULE 3
    add_h1(doc, "MODULE 3: Corporate Biography & Governance Architecture")
    add_h2(doc, "3.1 Chronological Narrative Biography")
    add_p(doc,
          "In September 1996, founder Zhong Shanshan established Zhejiang Thousand-Island Lake Yangshengtang Drinking Water Co., Ltd. in Hangzhou. Having observed widespread consumer mistrust toward municipal tap water, Zhong made a pivotal capital allocation decision in 1999: Nongfu Spring completely ceased manufacturing processed pure/distilled water, pivoting 100% of its resources toward natural spring water sources. The company launched its famous marketing campaign—'We do not produce water; we are merely porters of nature'—creating an enduring brand positioning that transformed a regional bottler into China's national beverage leader.")
    add_p(doc,
          "Throughout the 2000s and 2010s, management systematically deployed operating cash flows into securing long-term state mining licenses for 16 natural water sources. In 2011, management invested heavily in high-cost Log-6 cold-aseptic packaging lines to develop Oriental Leaf. While competitors dismissed sugar-free tea as a niche category, Nongfu Spring operated the infrastructure at modest initial returns for nearly a decade, building a massive cost and quality moat. By 2023–2025, as Chinese consumer preferences shifted decisively toward zero-sugar hydration, Oriental Leaf experienced explosive compounding, generating RMB 21.6 billion in FY2025 and solidifying the firm's dual-engine growth model.")

    add_h2(doc, "3.2 Shareholding Structure & Ultimate Beneficial Ownership")
    add_p(doc, "Nongfu Spring exhibits an exceptionally concentrated ownership structure dominated by its founder:")

    # Table 4: Shareholding & Governance
    t4 = doc.add_table(rows=4, cols=4)
    t4_widths = [2.2, 1.8, 1.4, 1.5]
    t4_align = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    t4_headers = ["Shareholder Entity", "Vehicle Type", "Effective Ownership (%)", "Voting Control Status"]
    for idx, text in enumerate(t4_headers):
        t4.cell(0, idx).paragraphs[0].add_run(text)

    t4_rows = [
        ["Zhong Shanshan (Direct & Indirect)", "Founder / Chairman / CEO", "84.0%", "Absolute Controlling Equity"],
        ["↳ Yangshengtang Co., Ltd.", "Onshore Holding Company", "67.2%", "Controlled via 98.38% Stake"],
        ["Public H-Share Holders (9633.HK)", "Institutional & Retail Float", "16.0%", "Free Float Capital"]
    ]
    for row_idx, row_data in enumerate(t4_rows):
        for col_idx, text in enumerate(row_data):
            t4.cell(row_idx + 1, col_idx).paragraphs[0].add_run(text)

    format_table(t4, t4_widths, t4_align)

    # MODULE 4
    add_h1(doc, "MODULE 4: Balance Sheet Fortitude & Financial Leverage Audit")
    add_h2(doc, "4.1 Comprehensive Financial Leverage Ledger")
    add_p(doc,
          "Applying our Comprehensive Debt Enforcer (integrating short-term borrowings, long-term debt, and capitalized lease liabilities under IFRS 16), Nongfu Spring demonstrates an pristine net cash balance sheet:")

    # Table 5: Financial Leverage Ledger
    t5 = doc.add_table(rows=8, cols=5)
    t5_widths = [2.5, 1.1, 1.1, 1.1, 1.1]
    t5_align = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                WD_ALIGN_PARAGRAPH.LEFT]

    t5_headers = ["Solvency Metric (RMB M)", "FY2023", "FY2024", "FY2025", "Credit Health Assessment"]
    for idx, text in enumerate(t5_headers):
        t5.cell(0, idx).paragraphs[0].add_run(text)

    t5_rows = [
        ["Short-Term Debt & Current Portion", "4,203", "5,820", "6,115", "Working capital lines"],
        ["Long-Term Debt (Bonds/Loans)", "0", "0", "0", "Zero long-term bank debt"],
        ["Capitalized Lease Liabilities", "532", "684", "742", "ROU warehouse/depot leases"],
        ["Total Comprehensive Financial Debt", "4,735", "6,504", "6,857", "Sum of borrowings + leases"],
        ["(-) Cash & Short-Term Investments", "21,328", "24,150", "28,940", "Pristine liquid cash buffer"],
        ["Net Financial Debt (Cash)", "(16,593)", "(17,646)", "(22,083)", "NET CASH FORTRESS"],
        ["Total Shareholder Equity", "28,458", "33,210", "41,520", "High book value compounding"]
    ]
    for row_idx, row_data in enumerate(t5_rows):
        for col_idx, text in enumerate(row_data):
            t5.cell(row_idx + 1, col_idx).paragraphs[0].add_run(text)

    format_table(t5, t5_widths, t5_align)

    add_h2(doc, "4.2 Solvency Targets & Credit Clearance Horizons")
    add_p(doc, "Debt Clearance Horizon = Total Debt / Operating Cash Flow (OCF):")
    add_p(doc, "• FY2025 Debt Clearance Horizon: RMB 6,857M / RMB 18,450M = 0.37 Years (0.37x OCF).")
    add_p(doc,
          "• Credit Risk Status: PASSED (Far below the 4.0x Critical Overextension Warning threshold). Total financial liabilities are fully covered by just 4.5 months of operating cash flow.")

    add_h2(doc, "4.3 3-Step DuPont Decomposition Vector")
    add_p(doc, "Deconstructing Return on Equity (ROE = Net Margin x Asset Turnover x Equity Multiplier):")

    # Table 6: DuPont Vector
    t6 = doc.add_table(rows=5, cols=5)
    t6_widths = [2.2, 1.1, 1.1, 1.1, 1.4]
    t6_align = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                WD_ALIGN_PARAGRAPH.LEFT]

    t6_headers = ["DuPont Component", "FY2023", "FY2024", "FY2025", "Vector Driver Analysis"]
    for idx, text in enumerate(t6_headers):
        t6.cell(0, idx).paragraphs[0].add_run(text)

    t6_rows = [
        ["(1) Net Profit Margin (%)", "28.3%", "28.2%", "30.2%", "Operating Efficiency Core"],
        ["(2) Asset Turnover Ratio (x)", "0.94x", "0.91x", "0.96x", "High Asset Velocity"],
        ["(3) Equity Multiplier (x)", "1.51x", "1.48x", "1.41x", "Declining Financial Leverage"],
        ["(=) Return on Equity (ROE %)", "40.2%", "38.0%", "40.9%", "Powered by Margin & Velocity"]
    ]
    for row_idx, row_data in enumerate(t6_rows):
        for col_idx, text in enumerate(row_data):
            t6.cell(row_idx + 1, col_idx).paragraphs[0].add_run(text)

    format_table(t6, t6_widths, t6_align)

    add_h2(doc, "4.4 Asset Substance & Impairment Audit")
    add_p(doc, "• Goodwill & Net Intangible Assets: RMB 460 Million (0.79% of Total Assets).")
    add_p(doc, "• Tangible Book Value Equity Core: RMB 41,060 Million (98.89% of Total Shareholder Equity).")
    add_p(doc,
          "• Balance Sheet Fortitude Verdict: The balance sheet is exceptionally clean, devoid of capitalized software or acquisition goodwill. Over 98.8% of shareholder equity is backed by hard, tangible cash, short-term treasury deposits, and fully operational bottling property, plant, and equipment.")

    # MODULE 5
    add_h1(doc, "MODULE 5: Earnings Quality & Cash Flow Physics Audit")
    add_h2(doc, "5.1 Revenue-to-Cash Conversion Ledger")
    add_p(doc, "Owner's Earnings (OE) = Net Income + D&A - Maintenance CapEx:")

    # Table 7: Owner's Earnings Bridge
    t7 = doc.add_table(rows=6, cols=5)
    t7_widths = [2.5, 1.1, 1.1, 1.1, 1.1]
    t7_align = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                WD_ALIGN_PARAGRAPH.RIGHT]

    t7_headers = ["Cash Flow Metric (RMB M)", "FY2023", "FY2024", "FY2025", "3-Year Average"]
    for idx, text in enumerate(t7_headers):
        t7.cell(0, idx).paragraphs[0].add_run(text)

    t7_rows = [
        ["Net Income", "12,079", "12,120", "15,868", "13,356"],
        ["(+) Noncash D&A", "2,810", "3,150", "3,480", "3,147"],
        ["(-) Maintenance CapEx (42.5% of D&A)", "(1,194)", "(1,339)", "(1,479)", "(1,337)"],
        ["(=) Owner's Earnings (OE)", "13,695", "13,931", "17,869", "15,165"],
        ["OE Conversion Ratio (OE / Net Income)", "113.4%", "114.9%", "112.6%", "113.5%"]
    ]
    for row_idx, row_data in enumerate(t7_rows):
        for col_idx, text in enumerate(row_data):
            t7.cell(row_idx + 1, col_idx).paragraphs[0].add_run(text)

    format_table(t7, t7_widths, t7_align)

    add_h2(doc, "5.2 Capital Intensity & Operational Velocity Matrix")
    add_p(doc,
          "• 5-Year Gross Profit Margin Standard Deviation (σ): 1.62% (Demonstrates elite pricing power and input cost pass-through capability).")
    add_p(doc, "• Capital Intensity Ratio (CapEx / OCF): 21.1% in FY2025 (Capital-Light FCF Generator).")
    add_p(doc, "• Cash Conversion Cycle (CCC): DIO (52.4 days) + DSO (4.8 days) - DPO (102.8 days) = -45.6 Days.")
    add_p(doc,
          "• Cash Efficiency Diagnostic: Nongfu Spring operates a self-funding business model. Because distributors pay upfront (DSO 4.8 days) while suppliers extend 100+ day credit terms (DPO 102.8 days), growth generates spontaneous working capital cash inflows, eliminating reliance on external capital.")

    # MODULE 6
    add_h1(doc, "MODULE 6: Strategic Franchise Moat & Longevity Judgment")
    add_h2(doc, "6.1 Structural Defense Matrix (Pillar Scoring)")

    # Table 8: Structural Defense Matrix
    t8 = doc.add_table(rows=5, cols=4)
    t8_widths = [2.2, 0.8, 2.5, 1.4]
    t8_align = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT]

    t8_headers = ["Moat Defense Pillar", "Score", "Strategic Evidence Evaluation", "Moat Rating"]
    for idx, text in enumerate(t8_headers):
        t8.cell(0, idx).paragraphs[0].add_run(text)

    t8_rows = [
        ["Customer Lock-In & Switching Costs", "2 / 5",
         "Low friction at retail POS; relies on brand equity and health preference rather than structural switching barriers.",
         "MODERATE"],
        ["Unit Economic Positioning & Scale", "5 / 5",
         "In-situ bottling at 16 natural sources creates an irreproducible logistics cost advantage (60.5% Gross Margin).",
         "WIDE MOAT"],
        ["Competitive Advantage Period (CAP)", "4 / 5",
         "Secured mining rights and Log-6 cold-aseptic scale erect high multi-year capital barriers for potential entrants.",
         "STRONG"],
        ["Antifragile Structural Resilience", "4 / 5",
         "Defensive CPG staple; negative working capital cycle absorbs petrochemical and macroeconomic shocks.",
         "ANTIFRAGILE"]
    ]
    for row_idx, row_data in enumerate(t8_rows):
        for col_idx, text in enumerate(row_data):
            t8.cell(row_idx + 1, col_idx).paragraphs[0].add_run(text)

    format_table(t8, t8_widths, t8_align)

    add_h2(doc, "6.2 Quality Score & Asset Categorization")
    add_p(doc, "• Total Pillar Score: 15 / 20 Points")
    add_p(doc, "• Overall Quality Score = (15 / 20) * 100% = 75.00%")
    add_p(doc, "• Asset Categorization: GOOD (High-Quality Cash Engine / Superior Operational Scale)")

    add_h2(doc, "6.3 The 10-Year Terminal Failure Vector ('The Kill Shot')")
    add_p(doc,
          "• Existential Degradation Catalyst: Channel disintermediation combined with localized source contamination. A rapid shift toward automated direct-to-consumer delivery could disrupt the traditional 2M+ distributor network. Simultaneously, any major environmental contamination or regulatory license reduction at core water sources (e.g., Lake Qiandao) would destroy the core 'natural water' brand promise, compressing margins toward commoditized purified water levels. (Structural Vulnerability Score: 2 / 5).")

    # MODULE 7
    add_h1(doc, "MODULE 7: Intrinsic Valuation & Action Price Matrix")
    add_h2(doc, "7.1 Quality-to-Penalty Translation Audit")
    add_p(doc,
          "To enforce margin of safety discipline, our absolute valuation model applies a qualitative penalty premium based on the business Quality Score:")
    add_p(doc, "• Max Margin of Safety (MoS) Penalty Cap = 20.0%")
    add_p(doc, "• Quality Score = 75.00%")
    add_p(doc, "• MoS Penalty Premium Formula = (1 - 0.7500) * 20.0% = +5.00% Required Hurdle Premium")

    add_h2(doc, "7.2 First-Principles Valuation Inputs")

    # Table 9: Valuation Inputs
    t9 = doc.add_table(rows=6, cols=3)
    t9_widths = [3.0, 1.8, 2.1]
    t9_align = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    t9_headers = ["Valuation Input Variable", "Baseline Parameter Value", "Input Rationale & Derivation"]
    for idx, text in enumerate(t9_headers):
        t9.cell(0, idx).paragraphs[0].add_run(text)

    t9_rows = [
        ["Baseline Owner's Earnings (OE_0)", "RMB 17,869.00 Million", "FY2025 Attributable NOPLAT + D&A - Maint CapEx"],
        ["Per Share Baseline OE_0 (HKD)", "HKD 1.8466 per share", "Converted at 1.1622 HKD/RMB FX Rate"],
        ["Net Cash Floor Per Share", "HKD 2.2820 per share", "RMB 22.083B Net Cash / 11.246B Shares"],
        ["Sustainable OE Growth Rate (g)", "11.50% CAGR", "Underpinned by sugar-free tea market expansion"],
        ["Investment Horizon (n) / Exit Yield", "3 Years / 10.0% Terminal Yield",
         "Equivalent to a conservative 10.0x EV/OE exit multiple"]
    ]
    for row_idx, row_data in enumerate(t9_rows):
        for col_idx, text in enumerate(row_data):
            t9.cell(row_idx + 1, col_idx).paragraphs[0].add_run(text)

    format_table(t9, t9_widths, t9_align)

    add_h2(doc, "7.3 First-Principles Value Bridge")
    add_p(doc, "1. Compounded Year-3 Owner's Earnings (OE_3):")
    add_p(doc, "   OE_3 = OE_0 * (1 + g)^3 = HKD 1.8466 * (1.115)^3 = HKD 2.5598 per share.")
    add_p(doc, "2. Year-3 Enterprise Value (EV_3 at 10% Terminal Yield):")
    add_p(doc, "   EV_3 = OE_3 / 0.10 = HKD 2.5598 / 0.10 = HKD 25.5980 per share.")
    add_p(doc, "3. Year-3 Expected Intrinsic Equity Value:")
    add_p(doc, "   Equity Value_3 = EV_3 + Net Cash Per Share = HKD 25.5980 + HKD 2.2820 = HKD 27.8800 per share.")

    add_h2(doc, "7.4 Buy-Side Intrinsic Action Price Matrix")
    add_p(doc,
          "Present Value Action Targets are calculated via: Action Price Target = Equity Value_3 / ((1 + Adjusted Hurdle)^3)")

    # Table 10: Action Price Matrix
    t10 = doc.add_table(rows=6, cols=6)
    t10_widths = [1.6, 0.9, 0.8, 0.9, 1.2, 1.5]
    t10_align = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                 WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    t10_headers = ["Action Target Tier", "Base Hurdle", "MoS Penalty", "Adjusted Hurdle", "Intrinsic Entry Price",
                   "Valuation Rationale / Action"]
    for idx, text in enumerate(t10_headers):
        t10.cell(0, idx).paragraphs[0].add_run(text)

    t10_rows = [
        ["Strong MoS Entry", "30.0%", "+5.00%", "35.0%", "HKD 11.33", "Maximum MoS Accumulation Floor"],
        ["Standard Value Entry", "20.0%", "+5.00%", "25.0%", "HKD 14.27", "Standard Risk-Adjusted Buy Target"],
        ["Fair Value Threshold", "10.0%", "+5.00%", "15.0%", "HKD 18.33", "Intrinsic Fair Value Benchmark"],
        ["Full Valuation / Exit", "4.0%", "+5.00%", "9.0%", "HKD 21.53", "Capital Reallocation Boundary"],
        ["Overvalued Boundary", "0.0%", "+5.00%", "5.0%", "HKD 24.08", "Zero Margin of Safety Floor"]
    ]
    for row_idx, row_data in enumerate(t10_rows):
        for col_idx, text in enumerate(row_data):
            t10.cell(row_idx + 1, col_idx).paragraphs[0].add_run(text)

    format_table(t10, t10_widths, t10_align)

    p_final = doc.add_paragraph()
    p_final.paragraph_format.space_before = Pt(8)
    p_final.paragraph_format.space_after = Pt(0)
    r_f = p_final.add_run(
        "VALUATION SUMMARY: At the current market price of HKD 43.78, Nongfu Spring trades significantly above its Year-3 Expected Intrinsic Equity Value of HKD 27.88 and its Standard Value Entry Target of HKD 14.27. The implied 3-year annual IRR at current market levels is negative (-14.2%). Portfolio managers should maintain a HOLD / TRIM stance until market pricing offers a sufficient margin of safety.")
    set_font(r_f, size_pt=9.5, color=RGB_PRIMARY, bold=True)

    # Save document
    doc.save(output_filename)
    print(f"Report generated successfully: {output_filename}")


if __name__ == "__main__":
    build_report("9633.HK_Equity_Research_Report.docx")