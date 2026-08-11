import sys
import datetime
import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import parse_xml, OxmlElement
from docx.oxml.ns import nsdecls, qn

# ==========================================
# PALETTE CONSTANTS & STYLING CONFIGURATION
# ==========================================
COLOR_PRIMARY = RGBColor(16, 44, 87)  # Deep Navy #102C57
COLOR_SECONDARY = RGBColor(53, 89, 142)  # Slate Blue #35598E
COLOR_BODY = RGBColor(40, 40, 40)  # Charcoal #282828
COLOR_MUTED = RGBColor(100, 100, 100)  # Muted Grey #646464

HEX_PRIMARY = "102C57"
HEX_SECONDARY = "35598E"
HEX_LIGHT_BG = "F4F6F9"
HEX_ZEBRA_BG = "F9FAFB"
HEX_BORDER = "D1D5DB"
HEX_CALLOUT_BG = "F0F4F8"
HEX_WHITE = "FFFFFF"

FONT_FAMILY = "Arial"


# ==========================================
# XML HELPER FUNCTIONS
# ==========================================
def set_cell_shading(cell, color_hex):
    """Applies background color shading to a table cell."""
    shading_elm = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading_elm)


def set_cell_margins(cell, top=100, bottom=100, left=120, right=120):
    """Sets explicit internal padding for a cell in dxa (1 pt = 20 dxa)."""
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m_name, m_val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{m_name}')
        node.set(qn('w:w'), str(m_val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)


def set_cell_borders(cell, top=None, bottom=None, left=None, right=None):
    """Sets explicit cell borders using XML snippets."""
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')

    borders = {'top': top, 'bottom': bottom, 'left': left, 'right': right}
    for b_name, b_val in borders.items():
        if b_val:
            b_elm = OxmlElement(f'w:{b_name}')
            b_elm.set(qn('w:val'), b_val.get('val', 'single'))
            b_elm.set(qn('w:sz'), str(b_val.get('sz', 4)))
            b_elm.set(qn('w:space'), '0')
            b_elm.set(qn('w:color'), b_val.get('color', 'auto'))
            tcBorders.append(b_elm)
        else:
            b_elm = OxmlElement(f'w:{b_name}')
            b_elm.set(qn('w:val'), 'none')
            tcBorders.append(b_elm)
    tcPr.append(tcBorders)


def add_p(doc, text="", align=WD_ALIGN_PARAGRAPH.LEFT, bold=False, italic=False,
          size_pt=10, color=COLOR_BODY, space_before=0, space_after=4, line_spacing=1.15):
    """Adds a standardized, styled paragraph to the document."""
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = line_spacing

    if text:
        run = p.add_run(text)
        run.bold = bold
        run.italic = italic
        run.font.name = FONT_FAMILY
        run.font.size = Pt(size_pt)
        run.font.color.rgb = color
    return p


def add_h1(doc, text):
    """Adds Heading 1 with Primary Accent styling and a bottom border rule."""
    p = add_p(doc, text, bold=True, size_pt=15, color=COLOR_PRIMARY, space_before=14, space_after=6)
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="4" w:color="{HEX_PRIMARY}"/></w:pBdr>')
    p._p.get_or_add_pPr().append(pBdr)
    return p


def add_h2(doc, text):
    """Adds Heading 2 with Secondary Accent styling."""
    return add_p(doc, text, bold=True, size_pt=12.5, color=COLOR_SECONDARY, space_before=10, space_after=4)


def add_h3(doc, text):
    """Adds Heading 3 with Primary Accent styling."""
    return add_p(doc, text, bold=True, size_pt=10.5, color=COLOR_PRIMARY, space_before=6, space_after=2)


def add_callout_box(doc, text, title=None):
    """Creates a full-width executive callout container with a thick left accent border."""
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False

    cell = table.cell(0, 0)
    cell.width = Inches(6.9)
    set_cell_shading(cell, HEX_CALLOUT_BG)
    set_cell_margins(cell, top=140, bottom=140, left=180, right=140)

    # Thick left border (24 dxa = 3pt), no top/bottom/right
    left_bdr = {'val': 'single', 'sz': 24, 'color': HEX_PRIMARY}
    set_cell_borders(cell, left=left_bdr)

    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.15

    if title:
        r_title = p.add_run(f"{title}\n")
        r_title.bold = True
        r_title.font.name = FONT_FAMILY
        r_title.font.size = Pt(10.5)
        r_title.font.color.rgb = COLOR_PRIMARY

    r_text = p.add_run(text)
    r_text.font.name = FONT_FAMILY
    r_text.font.size = Pt(9.5)
    r_text.font.color.rgb = COLOR_BODY

    add_p(doc, space_after=4)  # Buffer


def style_table(table, col_widths, alignments):
    """Applies institutional header styling, zebra striping, cell padding, and XML safety constraints."""
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False

    # Enable tblHeader and cantSplit
    header_tr = table.rows[0]._tr.get_or_add_trPr()
    header_tr.append(OxmlElement('w:tblHeader'))

    for row_idx, row in enumerate(table.rows):
        trPr = row._tr.get_or_add_trPr()
        trPr.append(OxmlElement('w:cantSplit'))

        is_header = (row_idx == 0)
        bg_color = HEX_PRIMARY if is_header else (HEX_ZEBRA_BG if row_idx % 2 == 1 else HEX_WHITE)

        for col_idx, cell in enumerate(row.cells):
            cell.width = col_widths[col_idx]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_shading(cell, bg_color)
            set_cell_margins(cell, top=100, bottom=100, left=120, right=120)

            # Subtle grid borders
            border_cfg = {'val': 'single', 'sz': 4, 'color': HEX_BORDER}
            set_cell_borders(cell, top=border_cfg, bottom=border_cfg, left=border_cfg, right=border_cfg)

            # Format text paragraphs inside table
            for p in cell.paragraphs:
                p.alignment = alignments[col_idx]
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                for run in p.runs:
                    run.font.name = FONT_FAMILY
                    if is_header:
                        run.font.size = Pt(9)
                        run.bold = True
                        run.font.color.rgb = RGBColor(255, 255, 255)
                    else:
                        run.font.size = Pt(8.5)
                        run.font.color.rgb = COLOR_BODY


# ==========================================
# MAIN REPORT BUILDER FUNCTION
# ==========================================
def build_report(output_filename="1024.HK_Equity_Research_Report.docx"):
    doc = Document()

    # 1. Page Setup (0.8 in Margins)
    for section in doc.sections:
        section.top_margin = Inches(0.8)
        section.bottom_margin = Inches(0.8)
        section.left_margin = Inches(0.8)
        section.right_margin = Inches(0.8)
        section.page_width = Inches(8.5)
        section.page_height = Inches(11.0)

    current_timestamp = datetime.datetime.now().strftime("%Y-%m-%d %H:%M UTC")

    # 2. Document Title & Subtitle
    add_p(doc, "快手 (1024.HK) - INSTITUTIONAL EQUITY RESEARCH", bold=True, size_pt=22, color=COLOR_PRIMARY,
          space_before=0, space_after=2)
    add_p(doc, "Comprehensive Operational, Forensic Credit, Strategic Moat, and Intrinsic Valuation Audit", bold=True,
          size_pt=11, color=COLOR_SECONDARY, space_after=8)

    # 3. Header Metadata Container Table (2x2)
    meta_table = doc.add_table(rows=2, cols=2)
    meta_widths = [Inches(3.45), Inches(3.45)]
    meta_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT]

    r0c0 = meta_table.cell(0, 0).paragraphs[0]
    r0c0.add_run("Target Entity: ").bold = True
    r0c0.add_run("Kuaishou Technology (1024.HK) | HKEX")

    r0c1 = meta_table.cell(0, 1).paragraphs[0]
    r0c1.add_run("Report Timestamp: ").bold = True
    r0c1.add_run(current_timestamp)

    r1c0 = meta_table.cell(1, 0).paragraphs[0]
    r1c0.add_run("Quality Classification: ").bold = True
    r1c0.add_run("100.0% Quality Score (Great Asset / Tier 1)")

    r1c1 = meta_table.cell(1, 1).paragraphs[0]
    r1c1.add_run("Core Performance: ").bold = True
    r1c1.add_run("45.80% 3Y Avg ROIC | Net Cash Fortress")

    for row in meta_table.rows:
        for cell in row.cells:
            set_cell_shading(cell, HEX_LIGHT_BG)
            set_cell_margins(cell, top=80, bottom=80, left=100, right=100)
            bdr = {'val': 'single', 'sz': 4, 'color': HEX_BORDER}
            set_cell_borders(cell, top=bdr, bottom=bdr, left=bdr, right=bdr)
            for p in cell.paragraphs:
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                for run in p.runs:
                    run.font.name = FONT_FAMILY
                    run.font.size = Pt(8.5)
                    run.font.color.rgb = COLOR_BODY

    add_p(doc, space_after=8)

    # Executive Callout Summary Box
    add_callout_box(
        doc,
        "EXECUTIVE SUMMARY: Kuaishou Technology (1024.HK) represents an unassailable net cash fortress backed by a pristine "
        "capital-light operating engine. With CNY 84.1B in liquid cash reserves, zero debt clearance risk, and an extraordinary "
        "3-year average ROIC of 45.80%, the enterprise converts GAAP reported profits into spendable cash at a 2.88x ratio. "
        "Its trust-based social community (信任电商) in China's lower-tier cities and proprietary AI video stack (Kling AI) "
        "form a highly defensible economic perimeter against competitor capital. Intrinsic valuation yields a Year-3 Expected "
        "Equity Value of 63.15 HKD per share, unlocking a Standard Entry target of 41.52 HKD (15% Hurdle) and a 14.00% current IRR.",
        "EXECUTIVE AUDIT SUMMARY & PM VERDICT"
    )

    # ==========================================
    # MODULE 1: BUSINESS MODEL ARCHITECTURE
    # ==========================================
    add_h1(doc, "MODULE 1: BUSINESS MODEL & OPERATIONAL ARCHITECTURE")

    add_h2(doc, "1.1 Core Product & Service Lineup (What)")
    add_p(doc,
          "Kuaishou Technology operates an algorithmic short-video, live-streaming, and content-driven e-commerce digital ecosystem "
          "in China. Powered by proprietary computer vision, high-concurrency recommendation models, and extensive distributed datacenter "
          "infrastructure, Kuaishou monetizes through three core operating divisions:")
    add_p(doc,
          "• Kuaishou Main App & Kuaishou Express: Primary content feeds serving over 400 million daily active users (DAUs), delivering "
          "short video clips, live streaming, real-time search, and integrated social interaction.", space_after=2)
    add_p(doc,
          "• Kuaishou E-Commerce (Kuaishou Shop): Closed-loop digital marketplace connecting merchants, multi-channel networks (MCNs), "
          "and retail consumers via trust-based live streams (信任电商) and embedded short-video buy buttons.",
          space_after=2)
    add_p(doc,
          "• Magnet Engine & Kling AI: Programmatic advertising network providing bidding auctions ( eCPM, CPC, CPA) alongside "
          "Kling AI, a native generative AI text-to-video architecture used for automated content creation.",
          space_after=6)

    add_h2(doc, "1.2 Revenue Mix & Strategic Division Roles")
    rev_table = doc.add_table(rows=4, cols=4)
    rev_widths = [Inches(2.5), Inches(1.2), Inches(1.2), Inches(2.0)]
    rev_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    headers = ["Segment / Division", "FY2025 Revenue (CNY M)", "% of Total Revenue", "Strategic Role"]
    for idx, h in enumerate(headers):
        rev_table.cell(0, idx).paragraphs[0].add_run(h)

    data_rev = [
        ["Online Marketing Services (Ads)", "81,462", "57.1%", "Primary Monetization Engine"],
        ["Live Streaming Services", "39,087", "27.4%", "High-Engagement Traffic Foundation"],
        ["Other Services (E-Commerce Cut)", "22,227", "15.6%", "High-Margin Commission Scale Engine"]
    ]
    for row_idx, row_data in enumerate(data_rev, start=1):
        for col_idx, text in enumerate(row_data):
            rev_table.cell(row_idx, col_idx).paragraphs[0].add_run(text)

    style_table(rev_table, rev_widths, rev_aligns)
    add_p(doc, space_after=8)

    add_h2(doc, "1.3 Economic Utility & Customer Bottlenecks Solved (Why & Who)")
    add_p(doc, "Kuaishou solves structural customer bottlenecks across three primary stakeholder archetypes:")
    add_p(doc,
          "1. Merchants & D2C Brands: Bypasses high customer acquisition costs (CAC) inherent in search-based traditional e-commerce "
          "by providing high-conversion, trust-driven live stream formats with high repeat purchase rates.",
          space_after=2)
    add_p(doc,
          "2. Content Creators & MCNs: Provides programmatic revenue monetization via virtual gifting splits and e-commerce "
          "sales commissions tuned for long-tail creators outside Tier-1 metropolitan centers.", space_after=2)
    add_p(doc,
          "3. Lower-Tier City Consumers: Delivers personalized, low-friction entertainment bundled with value-for-money social "
          "shopping experiences directly within mobile video feeds.", space_after=6)

    # ==========================================
    # MODULE 2: INDUSTRY ARCHITECTURE & VALUE CHAIN
    # ==========================================
    add_h1(doc, "MODULE 2: INDUSTRY ARCHITECTURE & VALUE CHAIN")

    add_p(doc,
          "Kuaishou operates within China's multi-trillion RMB digital advertising and live-streaming e-commerce landscape. "
          "While physical manufacturing industries suffer from capital intensity, digital platforms operate with extreme operating leverage.")

    add_h2(doc, "2.1 Value Chain Profit Pool Mapping")
    vc_table = doc.add_table(rows=5, cols=4)
    vc_widths = [Inches(1.8), Inches(1.8), Inches(1.5), Inches(1.8)]
    vc_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT]

    headers_vc = ["Value Chain Node", "Representative Players", "Margin Profile", "Profit Pool Classification"]
    for idx, h in enumerate(headers_vc):
        vc_table.cell(0, idx).paragraphs[0].add_run(h)

    data_vc = [
        ["CDN & Cloud Bandwidth", "Telecom Carriers, Cloud Providers", "Low / Commodity", "Valley (Capital Intensive)"],
        ["Content Creators / MCNs", "Individual Streamers, Agencies", "Variable / Fragmented", "Intermediate Node"],
        ["Platform Orchestrators", "Kuaishou, Douyin, Tencent", "High (50%+ Gross Margin)", "Mountain (Control Point)"],
        ["Payment & Logistics", "WeChat Pay, Alipay, SF Express", "Low Single-Digit", "Valley (Commoditized)"]
    ]
    for row_idx, row_data in enumerate(data_vc, start=1):
        for col_idx, text in enumerate(row_data):
            vc_table.cell(row_idx, col_idx).paragraphs[0].add_run(text)

    style_table(vc_table, vc_widths, vc_aligns)
    add_p(doc, space_after=8)

    add_h2(doc, "2.2 Competitive Landscape & Market Share")
    comp_table = doc.add_table(rows=4, cols=4)
    comp_widths = [Inches(1.8), Inches(1.5), Inches(1.8), Inches(1.8)]
    comp_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT]

    headers_comp = ["Competitor / Peer", "Core Ecosystem", "Market Positioning", "Relative Structural Trait"]
    for idx, h in enumerate(headers_comp):
        comp_table.cell(0, idx).paragraphs[0].add_run(h)

    data_comp = [
        ["Douyin (ByteDance)", "Short Video / Live Stream", "Dominant Market Leader", "Top-Down Algorithmic Curation"],
        ["Kuaishou (1024.HK)", "Short Video / E-Commerce", "Clear #2 Player (400M+ DAU)",
         "High-Trust Semi-Private Social Ties"],
        ["Weixin Channels", "WeChat Ecosystem", "Fastest-Growing Challenger", "Social Graph Integrated Traffic"]
    ]
    for row_idx, row_data in enumerate(data_comp, start=1):
        for col_idx, text in enumerate(row_data):
            comp_table.cell(row_idx, col_idx).paragraphs[0].add_run(text)

    style_table(comp_table, comp_widths, comp_aligns)
    add_p(doc, space_after=8)

    # ==========================================
    # MODULE 3: CORPORATE BIOGRAPHY & GOVERNANCE
    # ==========================================
    add_h1(doc, "MODULE 3: CORPORATE BIOGRAPHY & GOVERNANCE")

    add_h2(doc, "3.1 Chronological Narrative Biography")
    add_p(doc,
          "Kuaishou was founded in Beijing in 2011 by Cheng Yixiao as 'GIF Kuaishou', a mobile utility tool designed to create and share animated images. "
          "Recognizing that utility tools suffered from low user retention, Cheng partnered with software engineer Su Hua in 2013. Su Hua joined as CEO, "
          "introducing deep-learning recommendation algorithms that transformed the app into a social video network prioritized for grass-roots users in lower-tier Chinese cities.")
    add_p(doc,
          "Between 2016 and 2018, Kuaishou executed a pivotal capital allocation pivot: launching real-time live streaming in 2016 to unlock virtual gifting revenue, "
          "followed by the launching of Kuaishou E-Commerce in 2018 to convert social traffic into transactions. In February 2021, Kuaishou completed a USD 5.4 billion "
          "Hong Kong IPO (1024.HK). Late in 2021, Su Hua stepped down as CEO, handing full operational stewardship to co-founder Cheng Yixiao (who later assumed the Chairmanship in 2023). "
          "Under Cheng, Kuaishou achieved full GAAP profit turning points in FY2023 and deployed Kling AI in 2024 to lead generative video software commercialization.")

    add_h2(doc, "3.2 Shareholding Structure & Management Alignment")
    gov_table = doc.add_table(rows=4, cols=4)
    gov_widths = [Inches(2.0), Inches(1.5), Inches(1.5), Inches(1.9)]
    gov_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT]

    headers_gov = ["Shareholder / Entity", "Economic Stake (%)", "Voting Control Mechanics", "Alignment Assessment"]
    for idx, h in enumerate(headers_gov):
        gov_table.cell(0, idx).paragraphs[0].add_run(h)

    data_gov = [
        ["Tencent Holdings", "~17.0% - 19.0%", "Class B Ordinary (1 Vote/Sh)", "Strategic Ecosystem Partner"],
        ["Cheng Yixiao (CEO/Chair)", "~8.8%", "Class A Super-Voting (10 Votes/Sh)", "High Founder Skin-in-the-Game"],
        ["Su Hua (Co-Founder)", "~9.8% - 10.5%", "Class A Super-Voting (10 Votes/Sh)", "Co-Founder / Long-Term Holder"]
    ]
    for row_idx, row_data in enumerate(data_gov, start=1):
        for col_idx, text in enumerate(row_data):
            gov_table.cell(row_idx, col_idx).paragraphs[0].add_run(text)

    style_table(gov_table, gov_widths, gov_aligns)
    add_p(doc, space_after=8)

    # ==========================================
    # MODULE 4: BALANCE SHEET FORTITUDE & LEVERAGE
    # ==========================================
    add_h1(doc, "MODULE 4: BALANCE SHEET FORTITUDE & FINANCIAL LEVERAGE")

    add_p(doc,
          "Anti-Distortion Debt Definition Enforcement: Total Comprehensive Debt MUST integrate short-term borrowing, long-term debt, "
          "and capitalized lease liabilities under ASC 842 / IFRS 16.")

    add_h2(doc, "4.1 Comprehensive Solvency Ledger (In CNY Millions)")
    solv_table = doc.add_table(rows=8, cols=4)
    solv_widths = [Inches(3.0), Inches(1.3), Inches(1.3), Inches(1.3)]
    solv_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                   WD_ALIGN_PARAGRAPH.RIGHT]

    headers_solv = ["Balance Sheet Metric (CNY M)", "FY2023", "FY2024", "FY2025"]
    for idx, h in enumerate(headers_solv):
        solv_table.cell(0, idx).paragraphs[0].add_run(h)

    data_solv = [
        ["Short-Term Borrowings & Current Debt", "1,965", "1,980", "1,998"],
        ["Long-Term Debt (Notes/Loans)", "3,863", "13,812", "11,128"],
        ["Capitalized Lease Liabilities (IFRS 16)", "5,904", "5,744", "9,939"],
        ["Total Comprehensive Debt", "11,732", "21,536", "23,065"],
        ["(-) Cash, Cash Equivalents & ST Investments", "47,907", "51,269", "84,149"],
        ["Net Financial Debt / (Net Cash)", "(36,175)", "(29,733)", "(61,084)"],
        ["Total Shareholder Equity", "49,074", "62,024", "79,584"]
    ]
    for row_idx, row_data in enumerate(data_solv, start=1):
        for col_idx, text in enumerate(row_data):
            solv_table.cell(row_idx, col_idx).paragraphs[0].add_run(text)

    style_table(solv_table, solv_widths, solv_aligns)
    add_p(doc, space_after=8)

    add_h2(doc, "4.2 Solvency Targets & Credit Clearance Horizons")
    cred_table = doc.add_table(rows=4, cols=5)
    cred_widths = [Inches(2.5), Inches(1.1), Inches(1.1), Inches(1.1), Inches(1.1)]
    cred_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                   WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.CENTER]

    headers_cred = ["Solvency & Clearance Metric", "FY2023", "FY2024", "FY2025", "Audit Status"]
    for idx, h in enumerate(headers_cred):
        cred_table.cell(0, idx).paragraphs[0].add_run(h)

    data_cred = [
        ["Total Debt / Shareholder Equity", "0.24x", "0.35x", "0.29x", "PASSED"],
        ["Operating Cash Flow (OCF, CNY M)", "20,781", "29,787", "26,716", "PASSED"],
        ["Debt Clearance Horizon (Debt / OCF)", "0.56 Yrs", "0.72 Yrs", "0.86 Yrs", "PASSED (<0.5-1.5x)"]
    ]
    for row_idx, row_data in enumerate(data_cred, start=1):
        for col_idx, text in enumerate(row_data):
            cred_table.cell(row_idx, col_idx).paragraphs[0].add_run(text)

    style_table(cred_table, cred_widths, cred_aligns)
    add_p(doc, space_after=6)

    add_h2(doc, "4.3 DuPont 3-Step Analysis & Asset Substance")
    add_p(doc,
          "DuPont Decomposition Vector (FY2025): Net Profit Margin (13.04%) × Asset Turnover (0.87x) × Equity Multiplier (2.07x) = ROE (23.40%). "
          "Profitability and operational asset velocity drive shareholder equity expansion rather than excessive financial leverage.")
    add_p(doc,
          "Asset Substance Audit: Goodwill and Intangibles total CNY 3,657 million, representing a minimal 2.22% of Total Assets (CNY 164,504 million). "
          "Tangible Book Value Equity stands at CNY 75,927 million, confirming that book value is backed by hard liquid assets rather than inflated soft intangible assets.",
          space_after=6)

    # ==========================================
    # MODULE 5: EARNINGS QUALITY & CASH FLOW
    # ==========================================
    add_h1(doc, "MODULE 5: EARNINGS QUALITY & CASH FLOW")

    add_h2(doc, "5.1 Revenue-to-Cash Conversion Ledger (CNY Millions)")
    oe_table = doc.add_table(rows=6, cols=4)
    oe_widths = [Inches(3.0), Inches(1.3), Inches(1.3), Inches(1.3)]
    oe_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT]

    headers_oe = ["Owner's Earnings Bridge Line Item", "FY2023", "FY2024", "FY2025"]
    for idx, h in enumerate(headers_oe):
        oe_table.cell(0, idx).paragraphs[0].add_run(h)

    data_oe = [
        ["Reported Net Income (GAAP)", "6,399", "15,344", "18,624"],
        ["(+) Non-Cash D&A Add-Back", "4,137", "7,140", "7,195"],
        ["(-) Maintenance CapEx (80% D&A Applied)", "(3,310)", "(5,712)", "(5,756)"],
        ["(-/+) Working Capital Friction (0% Rev Applied)", "0", "0", "0"],
        ["(=) Calculated Owner's Earnings (OE)", "5,377", "14,341", "18,070"]
    ]
    for row_idx, row_data in enumerate(data_oe, start=1):
        for col_idx, text in enumerate(row_data):
            oe_table.cell(row_idx, col_idx).paragraphs[0].add_run(text)

    style_table(oe_table, oe_widths, oe_aligns)
    add_p(doc, space_after=6)

    add_h2(doc, "5.2 Operating Velocity & Cash Realization")
    add_p(doc,
          "Cash Realization Ratio: Over the trailing 3-year profitable period, Operating Cash Flow to Net Income averaged an extraordinary 2.88x. "
          "This superior cash conversion is driven by Kuaishou's negative working capital model (-25 to -35 Days Cash Conversion Cycle), where upfront "
          "payments from advertisers and held e-commerce transaction deposits generate cash inflows prior to merchant settlements.",
          space_after=6)

    # ==========================================
    # MODULE 6: STRATEGIC MOAT & LONGEVITY
    # ==========================================
    add_h1(doc, "MODULE 6: STRATEGIC FRANCHISE MOAT & LONGEVITY")

    add_h2(doc, "6.1 5-Pillar Structural Defense Scorecard")
    moat_table = doc.add_table(rows=6, cols=4)
    moat_widths = [Inches(2.5), Inches(1.0), Inches(1.5), Inches(1.9)]
    moat_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER,
                   WD_ALIGN_PARAGRAPH.LEFT]

    headers_moat = ["Moat Evaluation Pillar", "Score (1-5)", "Benchmark Status", "Core Audit Rationale"]
    for idx, h in enumerate(headers_moat):
        moat_table.cell(0, idx).paragraphs[0].add_run(h)

    data_moat = [
        ["Module 1.2 Balance Sheet Fortitude", "5 / 5", "Unassailable Fortress",
         "CNY 61B+ Net Cash; Debt Clearance < 0.86 Yrs"],
        ["Module 2.4 Pricing Power & Lock-In", "2 / 5", "Price-Taker",
         "Ad bidding dynamic; merchants switch if ROI drops"],
        ["Module 2.5 ROIC & Reinvestment", "5 / 5", "Elite Compounder",
         "3-Year Avg ROIC of 45.80% on capital-light engine"],
        ["Module 2.6 Owner's Cash Conversion", "5 / 5", "Pristine Cash Engine",
         "OCF/Net Income > 1.9x-2.88x; negative WC cycle"],
        ["Module 2.7 10-Year Moat Defense", "4 / 5", "Widening Moat",
         "Strong lower-tier trust network + native AI stack"]
    ]
    for row_idx, row_data in enumerate(data_moat, start=1):
        for col_idx, text in enumerate(row_data):
            moat_table.cell(row_idx, col_idx).paragraphs[0].add_run(text)

    style_table(moat_table, moat_widths, moat_aligns)
    add_p(doc, space_after=8)

    add_h2(doc, "6.2 Quality Score & Kahneman Protocol Synthesis")
    add_p(doc, "• Raw 5-Pillar Score Sum: 21 / 25 | Hard Circuit Breaker Audit: PASSED (No pillar scored 1).",
          space_after=2)
    add_p(doc,
          "• Kahneman Dominant Moat Protocol: Top 3 Pillars Selected [M1.2 (5) + M2.5 (5) + M2.6 (5)] = 15 / 15 Top 3 Sum.",
          space_after=2)
    add_p(doc,
          "• Mapped Overall Quality Score: 100.0% (Great Asset / Tier 1 Franchise). Unlocks 13.33x Terminal EV/OE Multiple (7.5% Yield Hurdle).",
          space_after=2)
    add_p(doc,
          "• The 10-Year Terminal Failure Vector ('Kill Shot'): A spatial/multimodal hardware paradigm shift (e.g., AI smart glasses) "
          "that bypasses 2D mobile feeds represents the single greatest long-term obsolescence threat.", space_after=6)

    # ==========================================
    # MODULE 7: INTRINSIC VALUATION & ACTION MATRIX
    # ==========================================
    add_h1(doc, "MODULE 7: INTRINSIC VALUATION & ACTION PRICE MATRIX")

    add_h2(doc, "7.1 First-Principles Valuation Inputs")
    val_inputs_table = doc.add_table(rows=8, cols=3)
    val_inputs_widths = [Inches(3.2), Inches(1.7), Inches(2.0)]
    val_inputs_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    headers_val = ["Valuation Parameter", "Assigned Value", "Derivation / Source"]
    for idx, h in enumerate(headers_val):
        val_inputs_table.cell(0, idx).paragraphs[0].add_run(h)

    data_val = [
        ["Baseline Owner's Earnings (OE_0)", "CNY 11,911.10 Million", "Normalized Step 3.3 Output"],
        ["FX Rate (CNY to HKD)", "1.0921", "Market Exchange Conversion"],
        ["Baseline OE Per Share (Market Curr)", "3.01 HKD", "CNY 2.75 × 1.0921 FX"],
        ["Sustainable Growth Rate (g)", "6.00%", "Conservative Clamped Growth"],
        ["ROIC-Tiered Terminal Exit Multiple", "13.33x EV/OE", "Tier 1 ROIC >= 20.0% Benchmark"],
        ["Terminal Yield Hurdle (Y_target)", "7.50%", "1 / 13.33x Multiple"],
        ["Net Cash Per Share Floor", "15.42 HKD", "CNY 61.08B Net Cash / Shares × FX"]
    ]
    for row_idx, row_data in enumerate(data_val, start=1):
        for col_idx, text in enumerate(row_data):
            val_inputs_table.cell(row_idx, col_idx).paragraphs[0].add_run(text)

    style_table(val_inputs_table, val_inputs_widths, val_inputs_aligns)
    add_p(doc, space_after=8)

    add_h2(doc, "7.2 Intrinsic Value Bridge Equation")
    add_p(doc, "Year 3 Projected OE per share = 3.01 HKD × (1 + 0.0600)^3 = 3.58 HKD", space_after=2)
    add_p(doc,
          "Year 3 Expected Intrinsic Equity Value = (3.58 HKD / 7.50% Terminal Yield) + 15.42 HKD Net Cash = 63.15 HKD per share",
          space_after=6)

    add_h2(doc, "7.3 Intrinsic Action Price Matrix (HKD)")
    act_table = doc.add_table(rows=6, cols=6)
    act_widths = [Inches(1.8), Inches(0.9), Inches(0.9), Inches(0.9), Inches(1.1), Inches(1.3)]
    act_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                  WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    headers_act = ["Action Signal Tier", "Base Hurdle", "MoS Penalty", "Adjusted Hurdle", "Target Entry Price",
                   "Valuation Rationale"]
    for idx, h in enumerate(headers_act):
        act_table.cell(0, idx).paragraphs[0].add_run(h)

    data_act = [
        ["Strong Buy Entry", "20.0%", "0.00%", "20.00%", "36.55 HKD", "30.0% Base IRR Equivalent"],
        ["Standard Value Entry", "15.0%", "0.00%", "15.00%", "41.52 HKD", "20.0% Base IRR Equivalent"],
        ["Current Market Price", "N/A", "N/A", "14.00%", "42.64 HKD", "Implied 3Y Return Rate"],
        ["Standard Exit Boundary", "4.0%", "0.00%", "4.00%", "56.14 HKD", "Fair Value Ceiling"],
        ["Strong Sell / Overvalued", "0.0%", "0.00%", "0.00%", "63.15 HKD", "Zero Return Ceiling"]
    ]
    for row_idx, row_data in enumerate(data_act, start=1):
        for col_idx, text in enumerate(row_data):
            act_table.cell(row_idx, col_idx).paragraphs[0].add_run(text)

    style_table(act_table, act_widths, act_aligns)
    add_p(doc, space_after=12)

    # Save document
    doc.save(output_filename)
    print(f"Report successfully built and saved to: {output_filename}")


if __name__ == "__main__":
    build_report()