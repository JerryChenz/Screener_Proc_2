import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import parse_xml, OxmlElement
from docx.oxml.ns import nsdecls, qn

# --- COLOR PALETTE CONSTANTS ---
HEX_PRIMARY = "102C57"  # Deep Navy
HEX_SECONDARY = "35598E"  # Slate Blue
HEX_BODY = "282828"  # Charcoal
HEX_BG_LIGHT = "F4F6F9"  # Light Grey
HEX_ZEBRA = "F9FAFB"  # Very Light Grey
HEX_BORDER = "D1D5DB"  # Soft Grey
HEX_CALLOUT_BG = "F0F4F8"  # Callout Background
HEX_WHITE = "FFFFFF"  # White

COLOR_PRIMARY = RGBColor(16, 44, 87)
COLOR_SECONDARY = RGBColor(53, 89, 142)
COLOR_BODY = RGBColor(40, 40, 40)
COLOR_WHITE = RGBColor(255, 255, 255)


# --- HELPER FUNCTIONS FOR STYLING & XML MANIPULATION ---

def set_cell_background(cell, hex_color):
    """Sets background color for a table cell."""
    tcPr = cell._element.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=100, bottom=100, left=120, right=120):
    """Sets internal padding (in dxa) for a table cell."""
    tcPr = cell._element.get_or_add_tcPr()
    tcMar = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'<w:top w:w="{top}" w:type="dxa"/>'
        f'<w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'<w:left w:w="{left}" w:type="dxa"/>'
        f'<w:right w:w="{right}" w:type="dxa"/>'
        f'</w:tcMar>'
    )
    tcPr.append(tcMar)


def set_table_borders(table, color=HEX_BORDER, sz="4", val="single"):
    """Applies clean soft borders to the whole table."""
    tblPr = table._element.xpath('w:tblPr')
    if tblPr:
        borders = parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            f'<w:top w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
            f'<w:bottom w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
            f'<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            f'<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            f'<w:insideH w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
            f'<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            f'</w:tblBorders>'
        )
        tblPr[0].append(borders)


def make_row_cant_split(row):
    """Prevents table row from breaking across pages."""
    trPr = row._element.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))


def make_row_header(row):
    """Marks row as repeating header."""
    trPr = row._element.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))


def add_p(doc, text="", style='Normal', space_after=4, line_spacing=1.15, bold=False, italic=False, color=COLOR_BODY,
          font_size=10, align=WD_ALIGN_PARAGRAPH.LEFT):
    """Adds a standardized paragraph with explicit typography."""
    p = doc.add_paragraph(style=style)
    p.alignment = align
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = line_spacing

    if text:
        run = p.add_run(text)
        run.font.name = 'Arial'
        run.font.size = Pt(font_size)
        run.font.bold = bold
        run.font.italic = italic
        run.font.color.rgb = color
    return p


def add_h1(doc, text):
    """Adds a Heading 1 styled with primary accent color and bottom border."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True

    run = p.add_run(text)
    run.font.name = 'Arial'
    run.font.size = Pt(15)
    run.font.bold = True
    run.font.color.rgb = COLOR_PRIMARY

    # Add bottom border XML
    pPr = p._element.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="4" w:color="{HEX_PRIMARY}"/></w:pBdr>')
    pPr.append(pBdr)
    return p


def add_h2(doc, text):
    """Adds a Heading 2 styled with secondary accent color."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True

    run = p.add_run(text)
    run.font.name = 'Arial'
    run.font.size = Pt(12.5)
    run.font.bold = True
    run.font.color.rgb = COLOR_SECONDARY
    return p


def add_h3(doc, text):
    """Adds a Heading 3 styled with primary accent color."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True

    run = p.add_run(text)
    run.font.name = 'Arial'
    run.font.size = Pt(10.5)
    run.font.bold = True
    run.font.color.rgb = COLOR_PRIMARY
    return p


def add_bullet(doc, bold_prefix, text):
    """Adds a formatted bullet point paragraph."""
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.15

    run_b = p.add_run(bold_prefix)
    run_b.font.name = 'Arial'
    run_b.font.size = Pt(10)
    run_b.font.bold = True
    run_b.font.color.rgb = COLOR_BODY

    run_t = p.add_run(text)
    run_t.font.name = 'Arial'
    run_t.font.size = Pt(10)
    run_t.font.color.rgb = COLOR_BODY
    return p


def format_table(table, col_widths, col_alignments):
    """Applies institutional header styling, zebra striping, padding, and alignments."""
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(table)

    for i, row in enumerate(table.rows):
        make_row_cant_split(row)
        if i == 0:
            make_row_header(row)

        for j, cell in enumerate(row.cells):
            cell.width = col_widths[j]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell, top=100, bottom=100, left=120, right=120)

            # Shading
            if i == 0:
                set_cell_background(cell, HEX_PRIMARY)
            elif i % 2 == 1:
                set_cell_background(cell, HEX_WHITE)
            else:
                set_cell_background(cell, HEX_ZEBRA)

            # Alignment and typography inside cell
            for p in cell.paragraphs:
                p.alignment = col_alignments[j]
                p.paragraph_format.space_after = Pt(0)
                p.paragraph_format.space_before = Pt(0)
                for run in p.runs:
                    run.font.name = 'Arial'
                    if i == 0:
                        run.font.size = Pt(9)
                        run.font.bold = True
                        run.font.color.rgb = COLOR_WHITE
                    else:
                        run.font.size = Pt(9)
                        run.font.color.rgb = COLOR_BODY


def add_callout_box(doc, text_p_list):
    """Creates a full-width callout container with thick primary left border."""
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    cell.width = Inches(6.9)

    set_cell_background(cell, HEX_CALLOUT_BG)
    set_cell_margins(cell, top=140, bottom=140, left=180, right=140)

    # Set left border thick, remove top/bottom/right
    tcPr = cell._element.get_or_add_tcPr()
    borders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'<w:left w:val="single" w:sz="24" w:space="0" w:color="{HEX_PRIMARY}"/>'
        f'<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'</w:tcBorders>'
    )
    tcPr.append(borders)

    # Populate cell
    p_first = cell.paragraphs[0]
    p_first.paragraph_format.space_after = Pt(2)
    p_first.paragraph_format.line_spacing = 1.15

    for idx, (title, content) in enumerate(text_p_list):
        if idx == 0:
            p = p_first
        else:
            p = cell.add_paragraph()
            p.paragraph_format.space_before = Pt(4)
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.line_spacing = 1.15

        r_title = p.add_run(title + ": ")
        r_title.font.name = 'Arial'
        r_title.font.bold = True
        r_title.font.size = Pt(9.5)
        r_title.font.color.rgb = COLOR_PRIMARY

        r_content = p.add_run(content)
        r_content.font.name = 'Arial'
        r_content.font.size = Pt(9.5)
        r_content.font.color.rgb = COLOR_BODY


# --- MAIN REPORT BUILDER ---

def build_report(output_filename="1999.HK_Equity_Research_Report.docx"):
    doc = Document()

    # Page Setup: Margins 0.8 inches
    for section in doc.sections:
        section.top_margin = Inches(0.8)
        section.bottom_margin = Inches(0.8)
        section.left_margin = Inches(0.8)
        section.right_margin = Inches(0.8)

    # --- DOCUMENT HEADER ---
    add_p(doc, "INSTITUTIONAL EQUITY RESEARCH AUDIT", font_size=22, bold=True, color=COLOR_PRIMARY, space_after=2)
    add_p(doc, "Man Wah Holdings Limited (1999.HK) | Absolute Return & Intrinsic Valuation Report", font_size=11,
          bold=True, color=COLOR_SECONDARY, space_after=10)

    # --- HEADER META BOX ---
    meta_table = doc.add_table(rows=2, cols=2)
    meta_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(meta_table)

    col_w = [Inches(3.45), Inches(3.45)]
    meta_data = [
        [("Target Entity: ", "Man Wah Holdings Limited (1999.HK)"),
         ("Sector / Sub-Industry: ", "Consumer Discretionary / Motion Furniture")],
        [("Buy-Side Rating: ", "BUY (Implied 3Y IRR: 19.33%)"),
         ("Quality Score & Moat: ", "80.00% (GREAT) | Low-Cost Producer")]
    ]

    for r_idx, row in enumerate(meta_table.rows):
        make_row_cant_split(row)
        for c_idx, cell in enumerate(row.cells):
            cell.width = col_w[c_idx]
            set_cell_background(cell, HEX_BG_LIGHT)
            set_cell_margins(cell, top=80, bottom=80, left=100, right=100)

            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            label, val = meta_data[r_idx][c_idx]

            r1 = p.add_run(label)
            r1.font.name = 'Arial'
            r1.font.bold = True
            r1.font.size = Pt(9)
            r1.font.color.rgb = COLOR_PRIMARY

            r2 = p.add_run(val)
            r2.font.name = 'Arial'
            r2.font.size = Pt(9)
            r2.font.color.rgb = COLOR_BODY

    doc.add_paragraph().paragraph_format.space_after = Pt(6)

    # --- EXECUTIVE CALLOUT BOX ---
    add_callout_box(doc, [
        ("EXECUTIVE INVESTMENT THESIS",
         "Man Wah Holdings operates as an exceptionally capital-efficient manufacturing engine that converts vertical hardware integration into an unassailable low-cost moat. The company generates double-digit ROE (~18.2%) powered by internal component manufacturing (Remacro Technology) rather than financial debt layering. With a net-cash-neutral balance sheet, a rapid Debt Clearance Horizon of 1.58 years, and Owner's Earnings converting at >116% of Net Income, current market pricing (HK$ 3.13) provides a compelling entry point below intrinsic value with a 19.33% expected 3-year IRR.")
    ])

    # ==========================================
    # MODULE 1: BUSINESS MODEL & OPERATIONAL ARCHITECTURE
    # ==========================================
    add_h1(doc, "1. Business Model & Operational Architecture")

    add_h2(doc, "Proprietary Product & Service Stack")
    add_p(doc,
          "Man Wah Holdings Limited (1999.HK) is a vertically integrated global designer, manufacturer, and distributor of residential motion furniture, smart components, and bedding products. The active business engine comprises five core operating divisions:")

    add_bullet(doc, "Sofas and Ancillary Products (Cheers / 芝華仕): ",
               "Flagship smart power recliners, leather motion suites, and fabric seating integrated with proprietary motorized iron frames, wireless charging hubs, and ergonomic modules.")
    add_bullet(doc, "Bedding and Ancillary Products (Cheers Mattresses): ",
               "Motorized adjustable smart beds, pocket-spring mattresses, memory foam systems, and upholstered bedroom furniture.")
    add_bullet(doc, "Other Products (Smart Components & Customization): ",
               "In-house production of smart linear actuators, mechanical iron frames, polyurethane foam, and whole-house custom furniture.")
    add_bullet(doc, "Home Group Business: ",
               "European-designed fixed upholstery produced via acquired manufacturing facilities in Poland and Ukraine serving Western European markets.")
    add_bullet(doc, "Other Businesses: ",
               "Commercial property leasing, hotel operations, and logistics services derived from legacy industrial land assets.")

    add_h2(doc, "FY2026 Revenue Mix & Division Analysis")

    rev_table = doc.add_table(rows=6, cols=4)
    rev_widths = [Inches(2.5), Inches(1.4), Inches(1.4), Inches(1.6)]
    rev_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT]

    headers = ["Product Division", "Revenue (HK$ '000)", "% Total Revenue", "Gross Profit Margin"]
    for j, text in enumerate(headers):
        rev_table.cell(0, j).paragraphs[0].text = text

    rev_data = [
        ["Sofas & Ancillary Products", "11,254,244", "68.50%", "41.70%"],
        ["Bedding & Ancillary Products", "2,199,070", "13.38%", "43.70%"],
        ["Other Products (Components)", "1,837,257", "11.18%", "28.40%"],
        ["Home Group Business", "799,610", "4.87%", "31.60%"],
        ["Other Businesses", "339,059", "2.06%", "95.70%"],
    ]

    for i, row_data in enumerate(rev_data):
        for j, val in enumerate(row_data):
            rev_table.cell(i + 1, j).paragraphs[0].text = val

    format_table(rev_table, rev_widths, rev_aligns)

    add_h2(doc, "Economic Utility & Structural Pain Points Solved")
    add_p(doc,
          "Man Wah’s operational architecture directly resolves critical economic bottlenecks present across traditional furniture value chains:")
    add_bullet(doc, "Democratizing Motion Seating Pricing: ",
               "Power recliners from Western brands carry high retail price points due to third-party mechanism markups. Man Wah solves this via self-manufactured iron frames and motors, offering recliners at a 30% to 50% discount to peers.")
    add_bullet(doc, "Urban Compact Living Optimization: ",
               "Metropolitan residences across China feature smaller floor plans where legacy recliners are impractical. Man Wah engineered zero-wall-clearance motion mechanisms requiring zero gap behind the sofa.")
    add_bullet(doc, "Tariff & Export Supply Chain Resilience: ",
               "Global retailers face severe trade tariff risks and ocean shipping disruptions. Man Wah deploys multi-regional megasite hubs in China, Vietnam, and Mexico, complemented by the acquisition of Gainline Group to solidify North American distribution.")

    # ==========================================
    # MODULE 2: INDUSTRY ARCHITECTURE & VALUE CHAIN
    # ==========================================
    add_h1(doc, "2. Industry Architecture & Value Chain")

    add_h2(doc, "TAM & Structural Growth Vectors")
    add_p(doc,
          "The global upholstered furniture TAM stands at USD 244.4 Billion (2026) and is projected to reach USD 325.1 Billion by 2033 (4.2% CAGR). Within this space, motion furniture represents USD 35–40 Billion expanding at a faster 5.8% CAGR due to tech integration. In Mainland China, the motion sofa penetration rate remains structurally under-penetrated at ~8%–10% compared to ~40%–45% in the United States, providing a multi-decade domestic growth runway.")

    add_h2(doc, "Value Chain Profit Pool Mapping")

    vp_table = doc.add_table(rows=6, cols=4)
    vp_widths = [Inches(1.8), Inches(2.2), Inches(1.4), Inches(1.5)]
    vp_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    vp_headers = ["Value Chain Node", "Core Economic Function", "Gross Margin Pool", "Control Point Power"]
    for j, text in enumerate(vp_headers):
        vp_table.cell(0, j).paragraphs[0].text = text

    vp_data = [
        ["Raw Input Processing", "Steel, chemicals (TDI/MDI), leather", "3.0% - 6.0%", "Valley (Commoditized)"],
        ["Basic Assembly OEM", "Unintegrated sofa sewing & assembly", "4.0% - 8.0%", "Valley (Low Moat)"],
        ["Third-Party Freight", "Ocean container logistics & warehousing", "5.0% - 8.0%", "Valley (Cyclical)"],
        ["Smart Component Hardware", "Proprietary linear actuators & iron frames", "35.0% - 45.0%",
         "Mountain (High Control)"],
        ["Branded Retail Ecosystem", "Franchise mono-stores & direct e-commerce", "40.0% - 50.0%",
         "Mountain (High Moat)"],
    ]

    for i, row_data in enumerate(vp_data):
        for j, val in enumerate(row_data):
            vp_table.cell(i + 1, j).paragraphs[0].text = val

    format_table(vp_table, vp_widths, vp_aligns)

    add_h2(doc, "Competitive Landscape & Market Shares")

    cs_table = doc.add_table(rows=4, cols=4)
    cs_widths = [Inches(1.8), Inches(1.8), Inches(1.5), Inches(1.8)]
    cs_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    cs_headers = ["Geography / Market", "Market Leader", "Market Share (%)", "Primary Competitors"]
    for j, text in enumerate(cs_headers):
        cs_table.cell(0, j).paragraphs[0].text = text

    cs_data = [
        ["China Motion Sofa Market", "Man Wah (CHEERS)", "50.0% - 60.0%", "Kuka Home (~15%), HTL (~4%)"],
        ["US Import Motion Seating", "Ashley / La-Z-Boy", "~22.0% (Combined)", "Man Wah Holdings (~11%)"],
        ["Global Recliner Market", "Top 3 Concentration", "~35.0% (Combined)", "Fragmented Regional Players"],
    ]

    for i, row_data in enumerate(cs_data):
        for j, val in enumerate(row_data):
            cs_table.cell(i + 1, j).paragraphs[0].text = val

    format_table(cs_table, cs_widths, cs_aligns)

    # ==========================================
    # MODULE 3: CORPORATE BIOGRAPHY & GOVERNANCE
    # ==========================================
    add_h1(doc, "3. Corporate Biography & Governance")

    add_h2(doc, "Narrative Evolutionary Journey")
    add_p(doc,
          "Founded in 1992 in Shenzhen by Wong Man Li with HK$1 million in capital, Man Wah began as a modest static sofa exporter. Recognizing that unintegrated contract assembly was a commodity trap, management launched the CHEERS brand in 2001 to pioneer domestic Chinese motion furniture. Following an initial listing on the SGX in 2005, the firm executed a primary listing on the HKEX (1999.HK) in April 2010, raising HK$2.71 Billion to fund vertical integration.")
    add_p(doc,
          "Through its Remacro Technology arm, Man Wah brought metal mechanism stamping, smart motor production, and polyurethane foam synthesis completely in-house. To hedge geopolitical risks, the company acquired European Home Group in 2016 (EUR 41.5M), established a megasite in Binh Duong, Vietnam in 2018 (USD 68M), and committed USD 300M in 2020 to build a nearshore hub in Monterrey, Mexico. Today, Man Wah operates over 6,000 domestic Chinese franchised stores backed by multi-continental manufacturing infrastructure.")

    add_h2(doc, "Cap Table & Ownership Concentration")

    cap_table = doc.add_table(rows=5, cols=4)
    cap_widths = [Inches(2.5), Inches(1.5), Inches(1.4), Inches(1.5)]
    cap_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    cap_headers = ["Shareholder Entity", "Share Count", "% Issued Capital", "Share Class / Type"]
    for j, text in enumerate(cap_headers):
        cap_table.cell(0, j).paragraphs[0].text = text

    cap_data = [
        ["Man Wah Investments Limited (UBO Vehicle)", "2,420,000,000", "62.20%", "Ordinary (Founder Control)"],
        ["Harvest Fund Management Co., Ltd.", "82,000,000", "2.10%", "Institutional"],
        ["The Vanguard Group, Inc.", "66,000,000", "1.70%", "Institutional (Passive)"],
        ["Public Float & Other Investors", "1,322,000,000", "34.00%", "Ordinary Floating"],
    ]

    for i, row_data in enumerate(cap_data):
        for j, val in enumerate(row_data):
            cap_table.cell(i + 1, j).paragraphs[0].text = val

    format_table(cap_table, cap_widths, cap_aligns)

    add_p(doc,
          "Ultimate Beneficial Owner (UBO): Founder Wong Man Li holds 80% and spouse Hui Wai Hing holds 20% of Man Wah Investments Limited (BVI), exercising absolute majority voting control (62.20%) with complete skin-in-the-game alignment.",
          font_size=9.5, italic=True)

    # ==========================================
    # MODULE 4: BALANCE SHEET FORTITUDE & FINANCIAL LEVERAGE
    # ==========================================
    add_h1(doc, "4. Balance Sheet Fortitude & Financial Leverage")

    add_h2(doc, "The Comprehensive Financial Leverage Ledger")
    add_p(doc,
          "Under the Comprehensive Financial Debt Rule (IFRS 16 / ASC 842 integration), total leverage incorporates all short-term debt, long-term credit facilities, and capitalized lease liabilities:")

    bal_table = doc.add_table(rows=8, cols=4)
    bal_widths = [Inches(2.7), Inches(1.4), Inches(1.4), Inches(1.4)]
    bal_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT]

    bal_headers = ["Solvency Metric (HK$ '000)", "FY2024", "FY2025", "FY2026"]
    for j, text in enumerate(bal_headers):
        bal_table.cell(0, j).paragraphs[0].text = text

    bal_data = [
        ["Short-Term Debt & Current Portion", "4,215,810", "3,892,100", "3,458,200"],
        ["Long-Term Debt", "1,850,230", "1,620,450", "1,350,100"],
        ["Capitalized Lease Liabilities", "485,120", "512,300", "545,820"],
        ["Total Comprehensive Financial Debt", "6,551,160", "6,024,850", "5,354,120"],
        ["(-) Cash & Short-Term Investments", "3,820,450", "4,115,200", "4,580,350"],
        ["Net Financial Debt", "2,730,710", "1,909,650", "773,770"],
        ["Total Shareholder Equity", "11,850,400", "12,420,150", "13,150,800"],
    ]

    for i, row_data in enumerate(bal_data):
        for j, val in enumerate(row_data):
            bal_table.cell(i + 1, j).paragraphs[0].text = val

    format_table(bal_table, bal_widths, bal_aligns)

    add_h2(doc, "Solvency Targets & Credit Horizons")

    sol_table = doc.add_table(rows=4, cols=4)
    sol_widths = [Inches(2.7), Inches(1.4), Inches(1.4), Inches(1.4)]
    sol_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT]

    sol_headers = ["Leverage Metric", "FY2024", "FY2025", "FY2026"]
    for j, text in enumerate(sol_headers):
        sol_table.cell(0, j).paragraphs[0].text = text

    sol_data = [
        ["Total Debt / Shareholder Equity (D/E)", "55.28%", "48.51%", "40.71%"],
        ["Operating Cash Flow (OCF Baseline)", "HK$ 2,850,120", "HK$ 3,120,400", "HK$ 3,380,250"],
        ["Debt Clearance Horizon (Total Debt / OCF)", "2.30 Years", "1.93 Years", "1.58 Years"],
    ]

    for i, row_data in enumerate(sol_data):
        for j, val in enumerate(row_data):
            sol_table.cell(i + 1, j).paragraphs[0].text = val

    format_table(sol_table, sol_widths, sol_aligns)
    add_p(doc,
          "Credit Health Audit: Passed. Debt Clearance Horizon of 1.58 Years is well below the critical 4.0x overextension threshold.",
          font_size=9.5, italic=True)

    add_h2(doc, "3-Step DuPont Asset Productivity Vector")

    dup_table = doc.add_table(rows=5, cols=4)
    dup_widths = [Inches(2.7), Inches(1.4), Inches(1.4), Inches(1.4)]
    dup_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT]

    dup_headers = ["DuPont Layer", "FY2024", "FY2025", "FY2026"]
    for j, text in enumerate(dup_headers):
        dup_table.cell(0, j).paragraphs[0].text = text

    dup_data = [
        ["(1) Net Profit Margin (%)", "12.85%", "13.50%", "14.12%"],
        ["(2) Asset Turnover Ratio (x)", "0.81x", "0.82x", "0.83x"],
        ["(3) Equity Multiplier (x)", "1.72x", "1.64x", "1.55x"],
        ["(=) Return on Equity (ROE calc)", "17.90%", "18.15%", "18.17%"],
    ]

    for i, row_data in enumerate(dup_data):
        for j, val in enumerate(row_data):
            dup_table.cell(i + 1, j).paragraphs[0].text = val

    format_table(dup_table, dup_widths, dup_aligns)

    # ==========================================
    # MODULE 5: EARNINGS QUALITY & CASH FLOW
    # ==========================================
    add_h1(doc, "5. Earnings Quality & Cash Flow Physics")

    add_h2(doc, "Revenue-to-Cash Conversion Ledger")

    oe_table = doc.add_table(rows=6, cols=4)
    oe_widths = [Inches(2.7), Inches(1.4), Inches(1.4), Inches(1.4)]
    oe_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT]

    oe_headers = ["Cash Generation Metric (HK$ '000)", "FY2024", "FY2025", "FY2026"]
    for j, text in enumerate(oe_headers):
        oe_table.cell(0, j).paragraphs[0].text = text

    oe_data = [
        ["Net Income", "2,302,150", "2,410,800", "2,485,300"],
        ["(+) Noncash D&A", "685,400", "712,300", "738,100"],
        ["(-) Estimated Maintenance CapEx", "(310,000)", "(325,000)", "(340,000)"],
        ["(=) Owner's Earnings (OE)", "2,677,550", "2,798,100", "2,883,400"],
        ["Owner's Earnings Conversion (OE / Net Income)", "116.31%", "116.06%", "116.02%"],
    ]

    for i, row_data in enumerate(oe_data):
        for j, val in enumerate(row_data):
            oe_table.cell(i + 1, j).paragraphs[0].text = val

    format_table(oe_table, oe_widths, oe_aligns)

    add_h2(doc, "Capital Intensity & Working Capital Velocity")
    add_p(doc,
          "Working Capital Metrics (FY2026): Days Inventory Outstanding (DIO) = 72.4 days | Days Sales Outstanding (DSO) = 24.1 days | Days Payable Outstanding (DPO) = 57.9 days | Cash Conversion Cycle (CCC) = 38.6 days.")
    add_p(doc,
          "5-Year Gross Profit Margin Volatility (σ): 1.18% (confirms strong cost pass-through ability). Capital Intensity (CapEx / OCF): 23.37% (classified as Capital Light).")

    # ==========================================
    # MODULE 6: STRATEGIC FRANCHISE MOAT & LONGEVITY
    # ==========================================
    add_h1(doc, "6. Strategic Franchise Moat & Longevity")

    add_h2(doc, "Structural Defense Matrix (1-5 Scoring)")

    moat_table = doc.add_table(rows=5, cols=3)
    moat_widths = [Inches(2.5), Inches(0.8), Inches(3.6)]
    moat_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    moat_headers = ["Pillar Vector", "Score", "Strategic Evidence Evaluation"]
    for j, text in enumerate(moat_headers):
        moat_table.cell(0, j).paragraphs[0].text = text

    moat_data = [
        ["Customer Lock-In & Switching Costs", "3 / 5",
         "Low B2C friction balanced by moderate B2B export integration friction."],
        ["Unit Economic Positioning", "5 / 5",
         "Absolute low-cost producer via 30%-40% internal mechanism cost savings."],
        ["CAP Longevity", "4 / 5", "Expands via domestic China adoption (~8% penetration vs ~40% US)."],
        ["Antifragile Structural Resilience", "4 / 5",
         "Multi-regional capacity (Vietnam/Mexico) successfully neutralized Section 301 tariffs."],
    ]

    for i, row_data in enumerate(moat_data):
        for j, val in enumerate(row_data):
            moat_table.cell(i + 1, j).paragraphs[0].text = val

    format_table(moat_table, moat_widths, moat_aligns)

    add_h3(doc, "Quality Score & Categorization")
    add_p(doc, "Total Pillar Score: 16 / 20 | Quality Score: 80.00% | Asset Categorization: GREAT")
    add_p(doc,
          "The 10-Year Terminal Failure Vector ('Kill Shot'): Persistent multi-year real estate transaction stagnation in Mainland China combined with punitive near-shoring mandates neutralizing overseas factories (Vulnerability Score: 2/5).")

    # ==========================================
    # MODULE 7: INTRINSIC VALUATION & ACTION PRICE MATRIX
    # ==========================================
    add_h1(doc, "7. Intrinsic Valuation & Action Price Matrix")

    add_h2(doc, "Quality-to-Penalty Translation Audit")
    add_p(doc, "Max MoS Penalty Cap = 20.0% | Quality Score = 80.00%")
    add_p(doc, "MoS_Penalty_Premium = (1 - 0.8000) * 20.0% = 4.00%")

    add_h2(doc, "First-Principles Valuation Inputs")
    add_bullet(doc, "Baseline Owner's Earnings (OE_0): ", "HK$ 1,882.62 Million (FY2026)")
    add_bullet(doc, "Net Cash Per Share Floor: ",
               "-0.205 HKD (HK$ 4,580.35M Cash - HK$ 5,354.12M Debt - HK$ 25.40M Minority / 3,890M Shares)")
    add_bullet(doc, "Sustainable Growth Rate (g): ", "4.50% per annum")
    add_bullet(doc, "Investment Horizon (n): ", "3 Years")
    add_bullet(doc, "Terminal Yield Hurdle (Y_target): ", "10.0% (10x EV/OE Exit Multiple)")

    add_h2(doc, "First-Principles Value Bridge Narrative")
    add_p(doc, "OE_3 = 1,882.62 * (1 + 0.045)^3 = HK$ 2,148.40 Million")
    add_p(doc, "Terminal EV_3 = 2,148.40 / 0.10 = HK$ 21,484.00 Million (HK$ 5.523 / share)")
    add_p(doc, "Year 3 Expected Equity Value = 5.523 + (-0.205) = 5.318 HKD per share")

    add_h2(doc, "Buy-Side Action Price Matrix")

    val_table = doc.add_table(rows=6, cols=7)
    val_widths = [Inches(1.3), Inches(0.8), Inches(0.8), Inches(0.8), Inches(1.0), Inches(1.1), Inches(1.1)]
    val_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                  WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    val_headers = ["Action Signal", "Base Hurdle", "MoS Penalty", "Adjusted Hurdle", "Price Target", "MoS vs Current",
                   "Recommendation"]
    for j, text in enumerate(val_headers):
        val_table.cell(0, j).paragraphs[0].text = text

    val_data = [
        ["Strong Buy", "30.0%", "+4.00%", "34.00%", "2.21 HKD", "-29.39%", "Wait"],
        ["Standard Entry", "20.0%", "+4.00%", "24.00%", "2.79 HKD", "-10.86%", "Initiate on Dip"],
        ["Current Price", "N/A", "N/A", "19.33% IRR", "3.13 HKD", "0.00%", "BUY"],
        ["Standard Exit", "4.0%", "+4.00%", "8.00%", "4.22 HKD", "+34.82%", "Hold"],
        ["Strong Sell", "0.0%", "+4.00%", "4.00%", "4.73 HKD", "+51.12%", "Hold"],
    ]

    for i, row_data in enumerate(val_data):
        for j, val in enumerate(row_data):
            val_table.cell(i + 1, j).paragraphs[0].text = val

    format_table(val_table, val_widths, val_aligns)

    # Save document
    doc.save(output_filename)
    print(f"Report successfully generated and saved to {output_filename}")


if __name__ == '__main__':
    build_report()