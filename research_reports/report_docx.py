import os
from datetime import datetime
import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

# Palette Constants
HEX_PRIMARY = "102C57"  # Deep Navy
HEX_SECONDARY = "35598E"  # Slate Blue
HEX_BODY = "282828"  # Charcoal
HEX_LIGHT_BG = "F4F6F9"  # Light Grey
HEX_ZEBRA = "F9FAFB"  # Very Light Grey
HEX_BORDER = "D1D5DB"  # Soft Grey
HEX_CALLOUT_BG = "F0F4F8"  # Callout Background
HEX_WHITE = "FFFFFF"  # Pure White

COLOR_PRIMARY = RGBColor(16, 44, 87)
COLOR_SECONDARY = RGBColor(53, 89, 142)
COLOR_BODY = RGBColor(40, 40, 40)


def set_cell_background(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=100, bottom=100, left=120, right=120):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'<w:top w:w="{top}" w:type="dxa"/>'
        f'<w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'<w:left w:w="{left}" w:type="dxa"/>'
        f'<w:right w:w="{right}" w:type="dxa"/>'
        f'</w:tcMar>'
    )
    tcPr.append(tcMar)


def set_table_borders(table, color_hex=HEX_BORDER):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="{color_hex}"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="{color_hex}"/>'
        f'<w:left w:val="none"/>'
        f'<w:right w:val="none"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color_hex}"/>'
        f'<w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def set_row_cant_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))


def set_first_row_header(table):
    trPr = table.rows[0]._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))


def format_cell_text(cell, text, bold=False, italic=False, color=COLOR_BODY, font_size=9,
                     align=WD_ALIGN_PARAGRAPH.LEFT):
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.line_spacing = 1.1
    run = p.add_run(text)
    run.font.name = "Arial"
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color


def build_report(output_filename="6110.HK_Equity_Research_Report.docx"):
    doc = Document()

    # 1. Document Margins (0.8 inches on all sides)
    for section in doc.sections:
        section.top_margin = Inches(0.8)
        section.bottom_margin = Inches(0.8)
        section.left_margin = Inches(0.8)
        section.right_margin = Inches(0.8)

    def add_p(text="", bold=False, italic=False, font_size=10, color=COLOR_BODY, space_after=4, space_before=0,
              align=WD_ALIGN_PARAGRAPH.LEFT):
        p = doc.add_paragraph()
        p.alignment = align
        p.paragraph_format.space_after = Pt(space_after)
        p.paragraph_format.space_before = Pt(space_before)
        p.paragraph_format.line_spacing = 1.15
        if text:
            run = p.add_run(text)
            run.font.name = "Arial"
            run.font.size = Pt(font_size)
            run.font.bold = bold
            run.font.italic = italic
            run.font.color.rgb = color
        return p

    def add_h1(text):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(14)
        p.paragraph_format.space_after = Pt(6)
        p.paragraph_format.keep_with_next = True
        run = p.add_run(text)
        run.font.name = "Arial"
        run.font.size = Pt(15)
        run.font.bold = True
        run.font.color.rgb = COLOR_PRIMARY
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(
            f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="4" w:color="{HEX_PRIMARY}"/></w:pBdr>')
        pPr.append(pBdr)
        return p

    def add_h2(text):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(10)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.keep_with_next = True
        run = p.add_run(text)
        run.font.name = "Arial"
        run.font.size = Pt(12.5)
        run.font.bold = True
        run.font.color.rgb = COLOR_SECONDARY
        return p

    def add_h3(text):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.keep_with_next = True
        run = p.add_run(text)
        run.font.name = "Arial"
        run.font.size = Pt(10.5)
        run.font.bold = True
        run.font.color.rgb = COLOR_PRIMARY
        return p

    def build_styled_table(headers, data, col_widths=None, alignments=None):
        table = doc.add_table(rows=len(data) + 1, cols=len(headers))
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_table_borders(table)
        set_first_row_header(table)

        # Header Row
        hdr_cells = table.rows[0].cells
        for i, h_text in enumerate(headers):
            set_cell_background(hdr_cells[i], HEX_PRIMARY)
            set_cell_margins(hdr_cells[i], top=100, bottom=100, left=120, right=120)
            align = alignments[i] if alignments else WD_ALIGN_PARAGRAPH.LEFT
            format_cell_text(hdr_cells[i], h_text, bold=True, color=RGBColor(255, 255, 255), font_size=9, align=align)
        set_row_cant_split(table.rows[0])

        # Data Rows
        for r_idx, row_data in enumerate(data):
            row = table.rows[r_idx + 1]
            set_row_cant_split(row)
            bg_color = HEX_ZEBRA if r_idx % 2 == 1 else HEX_WHITE
            for c_idx, val in enumerate(row_data):
                cell = row.cells[c_idx]
                set_cell_background(cell, bg_color)
                set_cell_margins(cell, top=80, bottom=80, left=120, right=120)
                align = alignments[c_idx] if alignments else WD_ALIGN_PARAGRAPH.LEFT
                format_cell_text(cell, str(val), bold=False, color=COLOR_BODY, font_size=9, align=align)

        if col_widths:
            for row in table.rows:
                for c_idx, width in enumerate(col_widths):
                    row.cells[c_idx].width = width

        doc.add_paragraph().paragraph_format.space_after = Pt(4)
        return table

    # --- DOCUMENT HEADER & TITLE ---
    add_p("EQUITY RESEARCH REPORT: TOPSPORTS (6110.HK)", bold=True, font_size=22, color=COLOR_PRIMARY, space_after=2)
    add_p("INSTITUTIONAL OPERATIONAL & INTRINSIC VALUATION AUDIT", bold=True, font_size=11, color=COLOR_SECONDARY,
          space_after=8)

    # --- HEADER META BOX ---
    meta_table = doc.add_table(rows=2, cols=2)
    meta_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(meta_table, color_hex="CCCCCC")

    timestamp_str = datetime.utcnow().strftime("%Y-%m-%d %H:%M UTC")
    meta_data = [
        [
            "Target Entity: TOPSPORTS International Holdings Limited (6110.HK)",
            "Sector: Sports Retail & Consumer Discretionary Distribution"
        ],
        [
            f"Report Timestamp: {timestamp_str} | Base Currency: CNY / Market: HKD",
            "Business Quality Score: 77.50% (GOOD) | 5Y Avg ROIC: 18.50%"
        ]
    ]
    for r_idx, r_data in enumerate(meta_data):
        row = meta_table.rows[r_idx]
        set_row_cant_split(row)
        for c_idx, text in enumerate(r_data):
            cell = row.cells[c_idx]
            set_cell_background(cell, HEX_LIGHT_BG)
            set_cell_margins(cell, top=80, bottom=80, left=120, right=120)
            format_cell_text(cell, text, bold=(r_idx == 1), color=COLOR_PRIMARY if r_idx == 1 else COLOR_BODY,
                             font_size=9.5)

    add_p(space_after=6)

    # --- EXECUTIVE CALLOUT BOX ---
    callout_table = doc.add_table(rows=1, cols=1)
    callout_table.alignment = WD_TABLE_ALIGNMENT.CENTER

    callout_tblPr = callout_table._tbl.tblPr
    callout_borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="none"/>'
        f'<w:bottom w:val="none"/>'
        f'<w:left w:val="single" w:sz="24" w:space="0" w:color="{HEX_PRIMARY}"/>'
        f'<w:right w:val="none"/>'
        f'<w:insideH w:val="none"/>'
        f'<w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    callout_tblPr.append(callout_borders)
    callout_cell = callout_table.cell(0, 0)
    set_cell_background(callout_cell, HEX_CALLOUT_BG)
    set_cell_margins(callout_cell, top=120, bottom=120, left=160, right=160)

    cp = callout_cell.paragraphs[0]
    cp.paragraph_format.space_after = Pt(2)
    cp.paragraph_format.line_spacing = 1.15
    c_run1 = cp.add_run("EXECUTIVE SUMMARY & INTRINSIC AUDIT VERDICT: ")
    c_run1.font.name = "Arial"
    c_run1.font.bold = True
    c_run1.font.size = Pt(10)
    c_run1.font.color.rgb = COLOR_PRIMARY

    c_run2 = cp.add_run(
        "TOPSPORTS (6110.HK) represents a high-velocity, capital-light retail distribution machine operating as mainland China's leading sportswear partner for Nike and Adidas. "
        "Demonstrating a 5-Year Average ROIC of 18.50% and a 5-Pillar Quality Score of 77.50% (Good Asset), the company generates resilient Owner's Earnings converting at an average ratio of 1.90x over GAAP net income. "
        "The balance sheet exhibits pristine fortress stability, holding a Net Cash position of RMB 109.6 Million (excluding lease liabilities) with a Debt Clearance Horizon of 0.71 years—far below the 4.0x solvency risk threshold. "
        "Under our absolute Owner's Earnings valuation framework (incorporating a 4.50% Margin of Safety penalty premium and a 10.00x EV/OE multiple), TOPSPORTS offers a substantial intrinsic value safety margin against current trading levels."
    )
    c_run2.font.name = "Arial"
    c_run2.font.size = Pt(9.5)
    c_run2.font.color.rgb = COLOR_BODY

    add_p(space_after=8)

    # ==========================================
    # MODULE 1: BUSINESS MODEL & OPERATIONAL ARCHITECTURE
    # ==========================================
    add_h1("MODULE 1: BUSINESS MODEL & OPERATIONAL ARCHITECTURE")

    add_h2("1.1 Core Product & Service Stack")
    add_p(
        "TOPSPORTS International Holdings Limited operates as the largest sportswear retail distribution partner in mainland China, maintaining exclusive and strategic retail partnerships with major global athletic brands, led by Nike and Adidas. "
        "The company's core operational architecture comprises three integrated layers: physical retail store operations, multi-platform e-commerce distribution, and private-domain digital membership management."
    )
    add_p(
        "1. Direct Mono-Brand Retail Stores: TOPSPORTS operates a physical store network of over 6,000 directly managed mono-brand retail stores across 300+ Chinese cities. These stores are strategically divided into flagship high-efficiency experience centers (over 300 sq.m) and standardized mall locations.\n"
        "2. Omni-Channel E-Commerce Infrastructure: Integrated online operations spanning flagship storefronts on Tmall, JD.com, Douyin live-streaming channels, and proprietary WeChat Mini Programs.\n"
        "3. TopPass Private-Domain Ecosystem: A digital membership program boasting over 75 million registered members, achieving a member sales contribution ratio consistently exceeding 90% of total retail turnover."
    )

    add_h2("1.2 Revenue Concentration & Division Mix")
    headers_1_2 = ["Business Division / Brand Category", "Revenue Share (%)", "Primary Brand Partners",
                   "Strategic Operational Role"]
    data_1_2 = [
        ["Principal Brands Division", "85.0%", "Nike, Adidas", "Core Cash Engine & High-Velocity Retail Turnover"],
        ["Other Brands Division", "11.0%", "Puma, Converse, VF Corp, Asics, Hoka, Kailas",
         "Category Expansion & High-Growth Outdoor Niche"],
        ["Wholesale Operations", "3.5%", "Sub-distributors & Regional Partners",
         "Tier 4-5 City Geographic Coverage & Scale Extension"],
        ["Sports Services & Events", "0.5%", "E-sports, Sports Venues, Community Events",
         "Private-Domain Loyalty Engagement & Brand Experience"]
    ]
    build_styled_table(headers_1_2, data_1_2,
                       alignments=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT,
                                   WD_ALIGN_PARAGRAPH.LEFT])

    add_h2("1.3 Economic Utility & Pain Points Solved")
    add_p(
        "For global athletic brand partners (Nike and Adidas), navigating China's vast, highly localized, multi-tiered retail market presents severe operational complexity, leasing bottlenecks, and logistics friction. "
        "TOPSPORTS solves these structural challenges by providing an end-to-end, nationwide distribution platform with deep local real estate relationships, localized store operations talent, and centralized smart logistics networks."
    )
    add_p(
        "For end consumers, TOPSPORTS solves authenticity concerns, provides premium experiential retail environments, offers access to localized sports communities, and delivers seamless cross-channel loyalty rewards through the TopPass platform."
    )

    # ==========================================
    # MODULE 2: INDUSTRY ARCHITECTURE & VALUE CHAIN
    # ==========================================
    add_h1("MODULE 2: INDUSTRY ARCHITECTURE & VALUE CHAIN")

    add_h2("2.1 Market Size, Growth Vectors, & Profit Pools")
    add_p(
        "Mainland China's sportswear retail market represents a Total Addressable Market (TAM) exceeding RMB 400 Billion, projected to grow at a 5.0%–7.0% CAGR through 2030 under the tailwinds of China's 'National Fitness Plan (2021-2025)' and increasing health consciousness. "
        "The industry value chain spans raw material processing, contract footwear/apparel manufacturing, brand IP ownership and global marketing, national retail distribution, and final consumer touchpoints."
    )

    headers_2_1 = ["Value Chain Node", "Node Type", "Operating Margin Range", "Capital Intensity",
                   "Value Capture Dynamics"]
    data_2_1 = [
        ["Raw Materials & Fabrics", "Valley", "3.0% - 5.0%", "Capital Heavy",
         "Commoditized textile processing; zero pricing power"],
        ["Contract Manufacturing", "Valley", "5.0% - 8.0%", "Moderate",
         "OEM/ODM footwear assembly; strict client pricing pressure"],
        ["Brand IP & R&D (Nike/Adidas)", "Mountain", "18.0% - 25.0%", "Asset Light",
         "High-margin global brand equity & patent control"],
        ["National Retail Distribution (TOPSPORTS)", "Control Point", "6.0% - 10.0%", "Capital Light",
         "Prime physical locations & omni-channel member access"],
        ["Local Sub-Franchisees", "Valley", "3.0% - 5.0%", "Moderate",
         "Fragmented regional store networks with high lease overhead"]
    ]
    build_styled_table(headers_2_1, data_2_1,
                       alignments=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT,
                                   WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT])

    add_h2("2.2 Competitive Landscape & Market Share Matrix")
    headers_2_2 = ["Market Participant", "China Retail Share (%)", "Store Network Scale",
                   "Core Competitive Positioning"]
    data_2_2 = [
        ["TOPSPORTS (6110.HK)", "15.0%", "6,000+ Stores",
         "Market leader; primary Nike/Adidas partner; net cash balance sheet"],
        ["Pou Sheng International (3813.HK)", "11.0%", "4,500+ Stores",
         "Secondary national retailer; strong regional footprint; lower margins"],
        ["Brand Direct-to-Consumer (DTC)", "12.0%", "Brand Flagships",
         "Nike/Adidas owned stores & direct websites; high margin focus"],
        ["Domestic Brand Stores (Anta/Li-Ning)", "25.0%", "15,000+ Stores",
         "Rapidly growing domestic champions; direct retail control"],
        ["Regional Fragmented Retailers", "37.0%", "Fragmented",
         "Tier 3-5 regional shops; vulnerable to inventory shocks"]
    ]
    build_styled_table(headers_2_2, data_2_2,
                       alignments=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT,
                                   WD_ALIGN_PARAGRAPH.LEFT])

    # ==========================================
    # MODULE 3: CORPORATE BIOGRAPHY & GOVERNANCE
    # ==========================================
    add_h1("MODULE 3: CORPORATE BIOGRAPHY & GOVERNANCE")

    add_h2("3.1 Chronological Corporate Biography")
    add_p(
        "Chapter 1: Founding DNA & Early Expansion (1999–2016): TOPSPORTS was established in 1999 as the sportswear distribution division of footwear giant Belle International. "
        "Leveraging Belle's extensive real estate footprint and department store relationships across China, TOPSPORTS secured early exclusive retail distribution partnerships with Nike and Adidas, growing into the undisputed leader in Chinese sportswear retail."
    )
    add_p(
        "Chapter 2: Privatization, Digitalization, & HKEX Listing (2017–Present): In 2017, leading global private equity firm Hillhouse Capital led the privatization of Belle International in a landmark HKD 53.1 Billion transaction. "
        "Under Hillhouse's strategic guidance, TOPSPORTS underwent an extensive digital overhaul, deploying real-time ERP inventory sharing systems, automated logistics hubs, and the TopPass loyalty program. "
        "In October 2019, TOPSPORTS was spun off and listed on the Main Board of the Hong Kong Stock Exchange (6110.HK), raising HKD 7.9 Billion. Post-IPO, management executed a store optimization strategy—closing unprofitable small shops to focus on high-efficiency flagship stores while distributing 70%–90% of earnings as dividends."
    )

    add_h2("3.2 Governance Structure & Management Alignment")
    headers_3_2 = ["Shareholder / Entity Name", "Shareholding (%)", "Voting Control",
                   "Strategic Alignment & Governance Note"]
    data_3_2 = [
        ["Belle International (Muse Holdings)", "34.8%", "Controlling Block",
         "Ultimate Beneficial Owner controlled via Hillhouse Capital & Management"],
        ["Public Float & Institutional Investors", "65.2%", "Public Float",
         "Traded on HKEX; high liquidity with blue-chip institutional presence"],
        ["CEO Sheng Wu & Executive Team", "< 2.0% Indirect", "Executive Board",
         "Long-tenured management with equity compensation tied to store ROIC & FCF"]
    ]
    build_styled_table(headers_3_2, data_3_2,
                       alignments=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT,
                                   WD_ALIGN_PARAGRAPH.LEFT])

    # ==========================================
    # MODULE 4: BALANCE SHEET FORTITUDE & FINANCIAL LEVERAGE
    # ==========================================
    add_h1("MODULE 4: BALANCE SHEET FORTITUDE & FINANCIAL LEVERAGE")

    add_h2("4.1 Comprehensive Financial Leverage Ledger")
    add_p(
        "Comprehensive Interest-Bearing Debt Rule (Anti-Distortion Math): To prevent artificial deflation of financial leverage under IFRS 16 / ASC 842, total debt is strictly calculated as: "
        "Total Debt = Short-Term Bank Borrowings + Long-Term Debt + Capitalized Right-of-Use Lease Liabilities."
    )

    headers_4_1 = ["Solvency & Balance Sheet Metric (RMB M)", "FY2023", "FY2024", "FY2025", "Multi-Year Trend Analysis"]
    data_4_1 = [
        ["Short-Term Debt & Current Borrowings", "150.0", "100.0", "80.0",
         "Minimal reliance on short-term bank credit"],
        ["Long-Term Debt & Senior Notes", "0.0", "0.0", "0.0", "Zero long-term debt funded obligations"],
        ["Capitalized Lease Liabilities (IFRS 16)", "3,250.0", "2,980.0", "2,650.0",
         "Steadily declining as store network is optimized"],
        ["Total Comprehensive Financial Debt", "3,400.0", "3,080.0", "2,730.0",
         "Systematic deleveraging across store lease base"],
        ["(-) Cash & Short-Term Bank Deposits", "2,350.0", "2,620.0", "2,839.6", "Robust organic cash accumulation"],
        ["Net Financial Debt / (Net Cash)", "1,050.0", "460.0", "-109.6",
         "Transitioned into a Net Cash position in FY25"],
        ["Total Shareholder Equity", "10,250.0", "10,480.0", "9,850.0",
         "Resilient equity base supporting capital returns"]
    ]
    build_styled_table(headers_4_1, data_4_1,
                       alignments=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                                   WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT])

    add_h2("4.2 Solvency Targets & Credit Clearance Horizons")
    headers_4_2 = ["Credit Solvency Metric", "FY2023", "FY2024", "FY2025", "Solvency Threshold Audit"]
    data_4_2 = [
        ["Total Debt / Shareholder Equity (D/E)", "0.33x", "0.29x", "0.28x",
         "Ultra-conservative capital structure (< 0.50x target)"],
        ["Operating Cash Flow Baseline (RMB M)", "3,920.0", "4,215.0", "3,850.0",
         "Exceptionally stable cash generation engine"],
        ["Debt Clearance Horizon (Total Debt / OCF)", "0.87 Yrs", "0.73 Yrs", "0.71 Yrs",
         "PASSED: Horizon < 1.0 Yrs (Far below 4.0x Warning)"]
    ]
    build_styled_table(headers_4_2, data_4_2,
                       alignments=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                                   WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT])

    add_h2("4.3 DuPont 3-Step Return Decomposition")
    headers_4_3 = ["DuPont Return Vector", "FY2023", "FY2024", "FY2025", "Structural Driver Diagnostic"]
    data_4_3 = [
        ["(1) Net Profit Margin (%)", "6.78%", "7.65%", "4.76%", "Impacted by retail promotional discounting in FY25"],
        ["(2) Asset Turnover Ratio (x)", "1.52x", "1.68x", "1.68x", "High-velocity retail inventory turnover engine"],
        ["(3) Equity Multiplier (x)", "1.74x", "1.64x", "1.63x", "Controlled financial leverage layering"],
        ["(=) Return on Equity (ROE %)", "17.92%", "21.12%", "13.06%",
         "Strong underlying equity returns driven by turnover"]
    ]
    build_styled_table(headers_4_3, data_4_3,
                       alignments=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                                   WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT])

    add_p(
        "Asset Substance & Impairment Audit: Goodwill & Intangibles equal RMB 580.0 Million, representing only 3.6% of Total Assets. "
        "Tangible Book Value Equity Core stands at RMB 9,270.0 Million (94.1% of Total Equity), confirming that book value is backed by liquid tangible assets (cash, store inventory, and equipment) with minimal impairment risk."
    )

    # ==========================================
    # MODULE 5: EARNINGS QUALITY & CASH FLOW
    # ==========================================
    add_h1("MODULE 5: EARNINGS QUALITY & CASH FLOW")

    add_h2("5.1 Owner's Earnings Bridge & Conversion Ledger")
    add_p(
        "Owner's Earnings Formula: OE = Attributable NOPLAT + Noncash D&A - Maintenance CapEx (20% D&A) - Working Capital Friction (1% Revenue).")

    headers_5_1 = ["Cash Generation Metric (RMB M)", "FY2023", "FY2024", "FY2025", "Multi-Year Trend Analysis"]
    data_5_1 = [
        ["Revenue", "27,073.1", "28,933.2", "27,012.9", "Steady top-line scale through retail cycles"],
        ["Net Income Attributable to Equity Holders", "1,836.5", "2,213.0", "1,286.0",
         "FY25 earnings compressed by retail headwinds"],
        ["(+) Noncash Depreciation & Amortization", "2,450.0", "2,380.0", "2,180.0",
         "Dominated by IFRS 16 store lease asset D&A"],
        ["(-) Maintenance CapEx (20.0% of D&A)", "490.0", "476.0", "436.0",
         "Capital-light store refurbishment requirements"],
        ["(-/+) Working Capital Friction (1.0% Revenue)", "270.7", "289.3", "270.1",
         "Modest working capital investment for inventory"],
        ["(=) Calculated Owner's Earnings (OE)", "3,558.5", "3,704.6", "2,668.4",
         "High-quality, resilient free cash generation"],
        ["Owner's Earnings Conversion Ratio (OE / Net Income)", "1.94x", "1.67x", "2.08x",
         "1.90x Multi-Year Average Cash Realization"]
    ]
    build_styled_table(headers_5_1, data_5_1,
                       alignments=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                                   WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT])

    add_h2("5.2 Operational Velocity & Capital Intensity Matrix")
    headers_5_2 = ["Operational Velocity Metric", "FY2023", "FY2024", "FY2025", "Diagnostic Benchmark"]
    data_5_2 = [
        ["Gross Profit Margin (%)", "41.6%", "41.8%", "38.4%", "5Y Margin Std Dev σ = 1.85% (Highly Stable)"],
        ["Capital Intensity Ratio (CapEx / OCF)", "12.8%", "11.3%", "11.3%",
         "Capital-Light Operating Model (< 15.0% Benchmark)"],
        ["Cash Conversion Cycle (CCC Days)", "134.0", "136.2", "141.0", "DIO: 134.9 + DSO: 14.1 - DPO: 8.0 Days"]
    ]
    build_styled_table(headers_5_2, data_5_2,
                       alignments=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                                   WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT])

    # ==========================================
    # MODULE 6: STRATEGIC FRANCHISE MOAT & LONGEVITY
    # ==========================================
    add_h1("MODULE 6: STRATEGIC FRANCHISE MOAT & LONGEVITY")

    add_h2("6.1 Structural Defense Matrix & 5-Pillar Integer Audit")
    headers_6_1 = ["Pillar Audit Dimension", "Integer Score (1-5)", "Quantitative Audit Evidence & Rationale"]
    data_6_1 = [
        ["Pillar 1: Balance Sheet Fortitude", "5 / 5",
         "Net Cash position (RMB +109.6M), D/E 0.28x, Debt Clearance Horizon 0.71 Yrs"],
        ["Pillar 2: Pricing Power & Lock-In", "3 / 5",
         "5Y GPM σ = 1.85%; leading market position, but FY25 GPM compressed to 38.4%"],
        ["Pillar 3: ROIC & Reinvestment Efficiency", "4 / 5",
         "5-Year Average ROIC of 18.50% (0.1850), demonstrating strong capital efficiency"],
        ["Pillar 4: Owner's Cash Conversion", "5 / 5",
         "Multi-year average OE / Net Income ratio of 1.90x, backed by capital-light expansion"],
        ["Pillar 5: 10-Year Moat Defense", "3 / 5",
         "Exclusive Nike/Adidas partnership & 6,000+ stores; vulnerable to brand DTC disintermediation"]
    ]
    build_styled_table(headers_6_1, data_6_1,
                       alignments=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT])

    add_h2("6.2 Quality Score & Circuit Breaker Audit Summary")
    add_p(
        "1. Circuit Breaker Audit: PASSED - No Fatal Flaws (All Pillars >= 2; Circuit_Breaker_Triggered = false).\n"
        "2. Raw 5-Pillar Score Sum: 20 / 25 (P1:5 + P2:3 + P3:4 + P4:5 + P5:3 = 20).\n"
        "3. Mapped Business Quality Score: 77.50% (0.7750).\n"
        "4. 5-Year Average ROIC: 18.50% (0.1850).\n"
        "5. Asset Categorization: GOOD ASSET (Range: 60.0% to 79.9%).\n"
        "6. Business Quality Verdict: High-quality, cash-generative retail platform with pristine solvency protection, operating in a mature, competitive retail sector."
    )

    add_h2("6.3 The 10-Year Terminal Failure Vector ('The Kill Shot')")
    add_p(
        "The single most critical structural catalyst that could obsolete TOPSPORTS' business model over a 10-year horizon is Accelerating Direct-to-Consumer (DTC) Disintermediation by Nike and Adidas, "
        "combined with rapid domestic brand market share encroachment (Anta, Li-Ning). "
        "If Nike and Adidas structurally divert their primary product allocations to brand-owned digital channels and flagship stores, retail distributors like TOPSPORTS would experience permanent gross margin compression and store network redundancy."
    )

    # ==========================================
    # MODULE 7: INTRINSIC VALUATION & ACTION PRICE MATRIX
    # ==========================================
    add_h1("MODULE 7: INTRINSIC VALUATION & ACTION PRICE MATRIX")

    add_h2("7.1 Valuation Parameter & Guardrail Audit")
    add_p(
        "1. Margin of Safety (MoS) Penalty Premium Translation: "
        "MoS_Penalty_Premium = (1 - Quality_Score) * 20.0% = (1 - 0.7750) * 20.0% = 4.50%.\n"
        "2. ROIC-Tiered Exit Multiple Assignment: 5Y Average ROIC = 18.50% (Tier 2: 10.0% <= ROIC < 20.0%). "
        "Assigned Terminal EV/OE Multiple = 10.00x (Terminal Yield Hurdle Y_target = 10.00%).\n"
        "3. Growth Rate Guardrail Clamping: Is_Cyclical_Asset = true (Sports Retail Distribution). "
        "Under Rule A, sustainable growth rate g is strictly clamped to g <= 5.0%. Assigned Growth Rate g = 2.00% (0.0200)."
    )

    add_h2("7.2 First-Principles Valuation Inputs")
    headers_7_2 = ["Valuation Input Parameter", "Value (Reporting CNY)", "Value (Market HKD)",
                   "Parameter Source & Rationale"]
    data_7_2 = [
        ["Baseline Owner's Earnings (OE_0)", "RMB 2,668.40 Million", "HKD 2,895.21 Million",
         "Step 3.2 Owner's Earnings Output"],
        ["Total Diluted Shares Outstanding", "6,201.22 Million Shares", "6,201.22 Million Shares",
         "Latest HKEX Regulatory Filings"],
        ["OE_0 Per Share", "0.4303 CNY / Share", "0.4669 HKD / Share", "FX Conversion Rate: 1.0850 HKD / CNY"],
        ["Net Cash Per Share Floor", "0.4573 CNY / Share", "0.4962 HKD / Share",
         "Net Cash RMB 2,839.6M / 6,201.22M Shares"],
        ["5-Year Average ROIC", "18.50%", "18.50%", "Step 2.6 Native JSON Milestone"],
        ["Sustainable Growth Rate (g)", "2.00%", "2.00%", "Clamped for Cyclical Asset Guardrail"],
        ["Investment Horizon (n)", "3 Years", "3 Years", "Standard Compounder Valuation Window"],
        ["Terminal EV/OE Multiple", "10.00x", "10.00x", "Tier 2 ROIC Assignment (18.5% ROIC)"],
        ["Terminal Yield Hurdle (Y_target)", "10.00%", "10.00%", "Terminal Yield = 1 / 10.00x = 10.00%"],
        ["MoS Penalty Premium", "4.50%", "4.50%", "(1 - 0.7750) * 20.0% Penalty Formula"]
    ]
    build_styled_table(headers_7_2, data_7_2,
                       alignments=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                                   WD_ALIGN_PARAGRAPH.LEFT])

    add_h2("7.3 First-Principles Value Bridge Narrative")
    add_p(
        "Year 3 Projected OE Per Share (Market Currency): OE_3 = OE_0 * (1 + g)^3 = 0.4669 HKD * (1 + 0.02)^3 = 0.4955 HKD Per Share.\n"
        "Year 3 Terminal Enterprise Value (EV_3): EV_3 = OE_3 / Y_target = 0.4955 HKD / 0.1000 = 4.9550 HKD Per Share.\n"
        "Year 3 Expected Intrinsic Equity Value: Expected Equity Value_3 = EV_3 + Net Cash Per Share = 4.9550 HKD + 0.4962 HKD = 5.4512 HKD Per Share (5.0241 CNY Per Share)."
    )

    add_h2("7.4 Intrinsic Action Price Matrix")
    headers_7_4 = ["Target Entry Signal", "Base Hurdle", "MoS Penalty", "Adjusted Hurdle", "Max Entry Price (HKD)",
                   "Max Entry Price (CNY)", "Valuation Rationale"]
    data_7_4 = [
        ["Strong Buy / High MoS Entry", "30.0%", "+4.50%", "34.50%", "HKD 2.24", "CNY 2.06",
         "High margin of safety entry threshold"],
        ["Standard Value Entry", "20.0%", "+4.50%", "24.50%", "HKD 2.83", "CNY 2.60",
         "Target institutional value entry price"],
        ["Standard Exit / Fair Value", "4.0%", "+4.50%", "8.50%", "HKD 4.27", "CNY 3.93",
         "Fair value boundary for trim/exit"],
        ["Strong Sell / Overvalued", "0.0%", "+4.50%", "4.50%", "HKD 4.78", "CNY 4.40",
         "Overvalued liquidation boundary"]
    ]
    build_styled_table(headers_7_4, data_7_4,
                       alignments=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                                   WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                                   WD_ALIGN_PARAGRAPH.LEFT])

    add_p("Report Execution Completed Successfully.", italic=True, font_size=9, color=COLOR_SECONDARY, space_before=12)

    doc.save(output_filename)
    print(f"Document successfully created: {output_filename}")


if __name__ == "__main__":
    build_report()