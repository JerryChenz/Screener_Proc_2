import os
import sys
from datetime import datetime
import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml, OxmlElement
from docx.oxml.ns import nsdecls, qn


def build_report(output_filename="PG_Institutional_IC_Report.docx"):
    doc = Document()

    # --------------------------------------------------------------------------
    # 1. PAGE SETUP & MARGINS (0.8 Inches on all sides)
    # --------------------------------------------------------------------------
    for section in doc.sections:
        section.top_margin = Inches(0.8)
        section.bottom_margin = Inches(0.8)
        section.left_margin = Inches(0.8)
        section.right_margin = Inches(0.8)

    # --------------------------------------------------------------------------
    # 2. INSTITUTIONAL PALETTE & TYPOGRAPHY CONSTANTS
    # --------------------------------------------------------------------------
    HEX_PRIMARY = "0B2545"  # Deep Navy (Headers & Major Structural Lines)
    HEX_SECONDARY = "134074"  # Slate Navy (Subheadings & Key Metrics)
    HEX_BODY = "1D2A44"  # Charcoal Slate (Body Text)
    HEX_LIGHT_BG = "EEF4F8"  # Institutional Light Ice (Meta Table Background)
    HEX_ZEBRA = "F6F8FA"  # Subtle Alternating Row Tint
    HEX_BORDER = "CCD2D9"  # Precision Soft Grey (Borders)
    HEX_CALLOUT_BG = "F0F4F9"  # Pale Ice Blue (Callout Background)
    HEX_WHITE = "FFFFFF"  # Pure White

    RGB_PRIMARY = RGBColor(11, 37, 69)
    RGB_SECONDARY = RGBColor(19, 64, 116)
    RGB_BODY = RGBColor(29, 42, 68)
    RGB_WHITE = RGBColor(255, 255, 255)

    FONT_FAMILY = "Arial"

    # --------------------------------------------------------------------------
    # 3. MODULAR XML HELPER FUNCTIONS
    # --------------------------------------------------------------------------
    def set_cell_background(cell, hex_color):
        tcPr = cell._tc.get_or_add_tcPr()
        for child in list(tcPr):
            if child.tag.endswith('shd'):
                tcPr.remove(child)
        shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
        tcPr.append(shd)

    def set_cell_margins(cell, top=80, bottom=80, left=100, right=100):
        tcPr = cell._tc.get_or_add_tcPr()
        for child in list(tcPr):
            if child.tag.endswith('tcMar'):
                tcPr.remove(child)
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
        tblPr = table._tbl.tblPr
        for child in list(tblPr):
            if child.tag.endswith('tblBorders'):
                tblPr.remove(child)
        borders = parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            f'<w:top w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
            f'<w:bottom w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
            f'<w:left w:val="none"/>'
            f'<w:right w:val="none"/>'
            f'<w:insideH w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
            f'<w:insideV w:val="none"/>'
            f'</w:tblBorders>'
        )
        tblPr.append(borders)

    def make_row_cant_split(row):
        trPr = row._tr.get_or_add_trPr()
        if not trPr.xpath('./w:cantSplit'):
            trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))

    def make_row_header(row):
        trPr = row._tr.get_or_add_trPr()
        if not trPr.xpath('./w:tblHeader'):
            trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))

    def add_p(text="", bold=False, italic=False, font_size=9.5, color=RGB_BODY,
              align=WD_ALIGN_PARAGRAPH.LEFT, space_before=0, space_after=4, line_spacing=1.15):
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
            run.font.size = Pt(font_size)
            run.font.color.rgb = color
        return p

    def add_h1(text):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(14)
        p.paragraph_format.space_after = Pt(5)
        p.paragraph_format.keep_with_next = True

        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(
            f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="4" w:color="{HEX_PRIMARY}"/></w:pBdr>')
        pPr.append(pBdr)

        run = p.add_run(text)
        run.bold = True
        run.font.name = FONT_FAMILY
        run.font.size = Pt(14.0)
        run.font.color.rgb = RGB_PRIMARY
        return p

    def add_h2(text):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(10)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.keep_with_next = True

        run = p.add_run(text)
        run.bold = True
        run.font.name = FONT_FAMILY
        run.font.size = Pt(11.5)
        run.font.color.rgb = RGB_SECONDARY
        return p

    def add_h3(text):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(7)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.keep_with_next = True

        run = p.add_run(text)
        run.bold = True
        run.font.name = FONT_FAMILY
        run.font.size = Pt(10.5)
        run.font.color.rgb = RGB_PRIMARY
        return p

    def add_bullet(bold_prefix, text, font_size=9.5, space_after=3):
        p = doc.add_paragraph(style='List Bullet')
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(space_after)
        p.paragraph_format.line_spacing = 1.15

        if bold_prefix:
            r_bold = p.add_run(bold_prefix)
            r_bold.bold = True
            r_bold.font.name = FONT_FAMILY
            r_bold.font.size = Pt(font_size)
            r_bold.font.color.rgb = RGB_BODY

        r_text = p.add_run(text)
        r_text.font.name = FONT_FAMILY
        r_text.font.size = Pt(font_size)
        r_text.font.color.rgb = RGB_BODY
        return p

    def add_callout_box(paragraphs_data, title="EXECUTIVE INVESTMENT THESIS & AUDIT FINDINGS"):
        tbl = doc.add_table(rows=1, cols=1)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False

        cell = tbl.cell(0, 0)
        cell.width = Inches(6.9)
        set_cell_background(cell, HEX_CALLOUT_BG)
        set_cell_margins(cell, top=120, bottom=120, left=140, right=140)

        tcPr = cell._tc.get_or_add_tcPr()
        for child in list(tcPr):
            if child.tag.endswith('tcBorders'):
                tcPr.remove(child)
        borders = parse_xml(
            f'<w:tcBorders {nsdecls("w")}>'
            f'<w:top w:val="none"/>'
            f'<w:left w:val="single" w:sz="24" w:space="0" w:color="{HEX_PRIMARY}"/>'
            f'<w:bottom w:val="none"/>'
            f'<w:right w:val="none"/>'
            f'</w:tcBorders>'
        )
        tcPr.append(borders)

        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = 1.15
        r_title = p.add_run(title)
        r_title.bold = True
        r_title.font.name = FONT_FAMILY
        r_title.font.size = Pt(10.5)
        r_title.font.color.rgb = RGB_PRIMARY

        for item in paragraphs_data:
            p_item = cell.add_paragraph()
            p_item.paragraph_format.space_before = Pt(2)
            p_item.paragraph_format.space_after = Pt(3)
            p_item.paragraph_format.line_spacing = 1.15
            if isinstance(item, tuple):
                prefix, body = item
                r_pre = p_item.add_run(prefix)
                r_pre.bold = True
                r_pre.font.name = FONT_FAMILY
                r_pre.font.size = Pt(9.5)
                r_pre.font.color.rgb = RGB_BODY

                r_b = p_item.add_run(body)
                r_b.font.name = FONT_FAMILY
                r_b.font.size = Pt(9.5)
                r_b.font.color.rgb = RGB_BODY
            else:
                r = p_item.add_run(item)
                r.font.name = FONT_FAMILY
                r.font.size = Pt(9.5)
                r.font.color.rgb = RGB_BODY

        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)

    def format_table(table, col_widths, alignments):
        set_table_borders(table)
        for i, row in enumerate(table.rows):
            make_row_cant_split(row)
            if i == 0:
                make_row_header(row)

            is_header = (i == 0)
            is_even = (i % 2 == 0) and not is_header

            for j, cell in enumerate(row.cells):
                cell.width = Inches(col_widths[j])
                align = alignments[j]

                set_cell_margins(cell, top=80, bottom=80, left=100, right=100)

                if is_header:
                    set_cell_background(cell, HEX_PRIMARY)
                elif is_even:
                    set_cell_background(cell, HEX_ZEBRA)
                else:
                    set_cell_background(cell, HEX_WHITE)

                for p in cell.paragraphs:
                    p.alignment = align
                    p.paragraph_format.space_before = Pt(0)
                    p.paragraph_format.space_after = Pt(0)
                    p.paragraph_format.line_spacing = 1.05
                    for run in p.runs:
                        run.font.name = FONT_FAMILY
                        if is_header:
                            run.bold = True
                            run.font.size = Pt(8.5)
                            run.font.color.rgb = RGB_WHITE
                        else:
                            run.font.size = Pt(8.5)
                            run.font.color.rgb = RGB_BODY

    # --------------------------------------------------------------------------
    # HEADER METADATA & TITLE
    # --------------------------------------------------------------------------
    add_p("Institutional Fundamental Research | Investment Committee Memorandum",
          bold=True, font_size=20, color=RGB_PRIMARY, space_before=0, space_after=2)
    add_p("Comprehensive Operational Architecture, Forensic Accounting, Capital Structure & Intrinsic Valuation Audit",
          bold=True, font_size=11.0, color=RGB_SECONDARY, space_before=0, space_after=8)

    # Metadata Table (2-column x 2-row table)
    meta_table = doc.add_table(rows=2, cols=2)
    meta_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    meta_table.autofit = False
    set_table_borders(meta_table, color="CCD2D9", sz="6")

    meta_widths = [3.45, 3.45]
    audit_time_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    meta_data = [
        [
            ("Target Entity: ", "The Procter & Gamble Company (NYSE: PG)"),
            ("Audit Timestamp: ", f"{audit_time_str} (Closed Market Mandate)")
        ],
        [
            ("Quality Score & Class: ", "75.00% | Good Asset (5-Pillar Sum: 19/25)"),
            ("Capital Return & Credit: ", "20.48% 5Y Avg ROIC | Aa3/AA- Balance Sheet Fortress")
        ]
    ]

    for r_idx, row in enumerate(meta_table.rows):
        make_row_cant_split(row)
        for c_idx, cell in enumerate(row.cells):
            cell.width = Inches(meta_widths[c_idx])
            set_cell_background(cell, HEX_LIGHT_BG)
            set_cell_margins(cell, top=70, bottom=70, left=100, right=100)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.1
            prefix, val = meta_data[r_idx][c_idx]
            r1 = p.add_run(prefix)
            r1.bold = True
            r1.font.name = FONT_FAMILY
            r1.font.size = Pt(8.5)
            r1.font.color.rgb = RGB_PRIMARY
            r2 = p.add_run(val)
            r2.font.name = FONT_FAMILY
            r2.font.size = Pt(8.5)
            r2.font.color.rgb = RGB_BODY

    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_before = Pt(0)
    p_sp.paragraph_format.space_after = Pt(6)

    # Executive Callout Box
    thesis_points = [
        ("Core Operational Machine: ",
         "Procter & Gamble represents an entrenched global consumer staple titan generating $87.0B in net sales across 10 essential, daily-use categories. The enterprise's structural competitive advantage is anchored in its 'Noticeable Superiority' formulation architecture, global distribution scale across 180+ countries, and ~$9.1B annual marketing reinvestment engine that commands a 15%–30% retail price premium over generic alternatives."),
        ("Forensic Quality & Cash Velocity: ",
         "P&G exhibits pristine earnings realization with an Owner's Earnings cash conversion ratio of 101.9% ($15.92B OE vs. $16.10B Net Income). A negative Cash Conversion Cycle (-17.5 days) ensures that working capital growth is fully funded by trade payables (DPO ~98.7 days) rather than equity capital, generating superior cash conversion efficiency across inflationary macro shocks."),
        ("Balance Sheet & Solvency Fortress: ",
         "Under comprehensive credit definitions (integrating $11.30B ST debt, $24.80B LT debt, and $1.15B capitalized leases), P&G carries $37.25B of total debt ($27.30B net debt). Supported by $19.56B in annual operating cash flow, the Debt Clearance Horizon stands at a conservative 1.90 years, securing top-tier commercial paper liquidity and credit ratings (Aa3/AA-)."),
        ("Valuation & Capital Allocation Decision: ",
         "From the perspective of a private owner evaluating long-term cash generation, P&G's Fundamental Intrinsic Value is calculated at $90.95 per share (based on a Tier-1 7.50% terminal yield hurdle on Year-3 Owner's Earnings of $7.70/share minus $11.75 net debt/share). Applying a disciplined 21.25% Margin of Safety establishes an Initial Entry Target of $71.63 per share. With current market quotes at $144.60 per share (implied 4.93% OE yield / 20.3x EV/OE), the equity trades at a 101.9% premium to entry hurdle. The Capital Allocation Committee mandates maintaining PG on the Watchlist until market dislocations offer an adequate margin of safety.")
    ]
    add_callout_box(thesis_points)

    # --------------------------------------------------------------------------
    # MODULE 1: BUSINESS MODEL & OPERATIONAL ARCHITECTURE
    # --------------------------------------------------------------------------
    add_h1("1. Business Model, Value Proposition & Operational Architecture")

    add_h2("1.1 Technical Core & Manufacturing Infrastructure")
    add_p(
        "The Procter & Gamble Company (NYSE: PG) operates as a specialized manufacturer and global brand orchestrator of daily-use consumer packaged goods. The operational architecture is organized into five empowered Sector Business Units (SBUs): Fabric & Home Care; Baby, Feminine & Family Care; Beauty; Health Care; and Grooming. Rather than competing on low-cost generic assembly, P&G's operating model relies on proprietary chemical engineering, high-speed automated converting lines, biological enzyme formulations, and mechanical blade micro-stamping that deliver scientifically demonstrable performance superiority.")
    add_p(
        "P&G's manufacturing footprint spans dozens of mega-facilities globally, integrating direct Vendor Managed Inventory (VMI) links and automated distribution logistics. In categories like Fabric Care, P&G leverages proprietary surfactant blends and cold-water enzyme catalysts (Tide, Ariel) that remove complex bio-stains at low wash temperatures. In Grooming, precision metallurgy and multi-blade ergonomic cartridges (Gillette, Venus) maintain microscopic edge sharpness across dozens of shaves. This technical core transforms bulk commodities (surfactants, polymer resins, fluff pulp, steel coils) into highly branded, high-margin unit consumables.")

    add_h2("1.2 Revenue Mix & Segmental Economics")
    add_p(
        "Based on audited financial statements for the fiscal year ended June 30, 2026, P&G generated $87.00 billion in consolidated net sales. The revenue mix, scale, and operational profit margins across the five SBUs are detailed below:")

    # Table 1: Revenue Mix
    rev_table = doc.add_table(rows=6, cols=5)
    rev_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    rev_table.autofit = False

    rev_headers = ["Sector Business Unit (SBU)", "FY26 Net Sales ($B)", "Mix (%)", "Operating Margin (%)",
                   "Core Anchor Brand Franchises"]
    for j, h in enumerate(rev_headers):
        rev_table.cell(0, j).paragraphs[0].text = h

    rev_rows = [
        ["Fabric & Home Care", "$30.45 B", "35.0%", "24.5%",
         "Tide, Ariel, Downy, Gain, Dawn, Cascade, Febreze, Swiffer"],
        ["Baby, Feminine & Family Care", "$21.75 B", "25.0%", "21.8%",
         "Pampers, Luvs, Always, Tampax, Always Discreet, Bounty, Charmin"],
        ["Beauty", "$15.66 B", "18.0%", "22.6%", "Head & Shoulders, Pantene, Herbal Essences, Old Spice, Olay, SK-II"],
        ["Health Care", "$12.18 B", "14.0%", "27.2%",
         "Oral-B, Crest, Vicks, Metamucil, Pepto-Bismol, Align, Neurobion"],
        ["Grooming", "$6.96 B", "8.0%", "28.5%", "Gillette, Venus, Braun, King C. Gillette, Series Shave Care"]
    ]
    for i, row_data in enumerate(rev_rows):
        for j, val in enumerate(row_data):
            rev_table.cell(i + 1, j).paragraphs[0].text = val

    format_table(rev_table, [1.8, 1.1, 0.7, 1.1, 2.2],
                 [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                  WD_ALIGN_PARAGRAPH.LEFT])

    add_p("", space_after=3)
    add_h2("1.3 Structural Customer Friction Solved (Why it Matters)")
    add_p(
        "P&G's customer value proposition addresses non-negotiable household biological and physical hygiene frictions where product failure creates immediate switching and economic penalties. In laundry, sub-standard generic detergents fail to eliminate sebum stains and odors, resulting in premature garment replacement and repeat wash cycles; Tide's cold-water formulation delivers quantifiable energy savings ($100+ annually per household) while preserving textile integrity. In infant care, diaper leakage causes infant sleep disruption and contact dermatitis; Pampers' absorbent core technology locks moisture away for up to 12 hours. In oral care, therapeutic dentifrices (Crest Pro-Health, Oral-B iO) clinically arrest gingivitis, preventing multi-thousand-dollar periodontal procedures. Consumers willingly pay a 15%–30% cash premium because the risk-adjusted cost of product failure vastly exceeds the small absolute dollar savings of generic alternatives.")

    add_h2("1.4 Key Accounts & Monetization Framework")
    add_p(
        "P&G distributes its product stack through a global omnichannel network spanning mass merchandisers, grocery stores, membership club warehouses, drugstores, department stores, and rapidly growing e-commerce platforms (accounting for ~18% of global sales). Customer concentration is led by Walmart Inc. and its affiliates, which represented approximately 16% of consolidated net sales in FY2026, FY2025, and FY2024. The top ten global retail customers collectively represent approximately 43% of total net sales.")
    add_p(
        "Monetization is entirely transaction-driven repeat consumable volume. P&G enforces disciplined pricing architecture backed by Joint Business Planning (JBP) with retail partners. Rather than simple price-taking, P&G acts as category captain for major retailers, optimizing shelf space layout, promo cadence, and inventory turns. Inflationary cost increases in petrochemicals, resins, and pulp are systematically passed through to wholesale list prices within 6 to 18 months, supported by package downsizing, trade promotion optimization, and premium tier innovation rollouts.")

    # --------------------------------------------------------------------------
    # MODULE 2: VALUE CHAIN PROFIT POOLS & COMPETITIVE POSITIONING
    # --------------------------------------------------------------------------
    add_h1("2. Value Chain Profit Pools & Competitive Positioning")

    add_h2("2.1 Ex-Factory TAM & Secular Growth Vectors")
    add_p(
        "The global Fast-Moving Consumer Goods (FMCG) household, personal care, and hygiene market represents a Total Addressable Market (TAM) of approximately $1.15 trillion. Long-term secular growth is projected at a 3.5%–4.5% CAGR, driven by two structural demographic forces: (1) expanding middle-class purchasing power and urban hygiene adoption across emerging markets (Latin America, Southeast Asia, India), and (2) premiumization in developed markets where aging demographics and health-conscious consumers demand specialized dermaceutical skincare, adult incontinence solutions, and active health remedies.")

    add_h2("2.2 Value Chain Profit Pool Deconstruct: Valleys vs. Mountains")
    add_p(
        "The FMCG value chain exhibits extreme disparity between gross top-line revenue distribution and operating profit capture. As mapped below, commoditized nodes suffer from severe price competition, while branded formulation and category orchestration nodes capture the overwhelming share of economic profits:")

    # Table 2: Value Chain Profit Pool
    vc_table = doc.add_table(rows=5, cols=5)
    vc_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    vc_table.autofit = False

    vc_headers = ["Value Chain Node", "Revenue Concentration", "Profit Pool Share", "Operating Margin Profile",
                  "Control Point Defensibility & Moat"]
    for j, h in enumerate(vc_headers):
        vc_table.cell(0, j).paragraphs[0].text = h

    vc_rows = [
        ["Upstream Raw Materials (Pulp, Resins, Surfactants)", "High Volume ($250B+)", "Low (~8%)",
         "6.0% – 9.0% (Valley)", "Commodity pricing; intense cyclical capacity competition; zero customer lock-in."],
        ["Contract Packaging & Third-Party Formulation", "Moderate ($100B+)", "Low (~5%)", "5.0% – 8.0% (Valley)",
         "Asset-heavy contract manufacturers; low switching costs; price-taker dynamics."],
        ["Branded Formulation & Brand Orchestration (P&G)", "High ($350B+)", "Dominant (~62%)",
         "20.0% – 28.5% (Mountain)",
         "Proprietary chemical IP; massive advertising scale; high brand equity & pricing power."],
        ["Retail Intermediaries (Mass, Grocery, E-Commerce)", "Massive ($1.15T)", "Moderate (~25%)",
         "3.0% – 6.0% (Valley)",
         "Physical real estate / logistics scale; razor-thin margins; dependent on anchor brands."]
    ]
    for i, row_data in enumerate(vc_rows):
        for j, val in enumerate(row_data):
            vc_table.cell(i + 1, j).paragraphs[0].text = val

    format_table(vc_table, [1.6, 1.1, 1.0, 1.3, 1.9],
                 [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                  WD_ALIGN_PARAGRAPH.LEFT])

    add_p("", space_after=3)
    add_h2("2.3 Peer Benchmarking Matrix")
    add_p(
        "P&G maintains superior profitability, return on capital, and pricing discipline compared to its global consumer staples peer group:")

    # Table 3: Peer Benchmarking
    peer_table = doc.add_table(rows=5, cols=6)
    peer_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    peer_table.autofit = False

    peer_headers = ["Company (Ticker)", "Global Market Share Position", "Customer Dependency", "Gross Margin (%)",
                    "Operating Margin (%)", "5Y Avg ROIC (%)"]
    for j, h in enumerate(peer_headers):
        peer_table.cell(0, j).paragraphs[0].text = h

    peer_rows = [
        ["Procter & Gamble (PG)", "#1 in Shave, Fabric, Diapers", "16% Top Customer (Walmart)", "50.2%", "22.7%",
         "20.5% (Best-in-Class)"],
        ["Unilever PLC (UL)", "#1 in Deodorants, Skin Cleansing", "~8% Top Customer", "43.5%", "16.8%",
         "15.8% (Regional Drag)"],
        ["Colgate-Palmolive (CL)", "#1 in Oral Care (Toothpaste)", "~11% Top Customer", "59.5%", "21.0%",
         "23.2% (High Margin)"],
        ["Kimberly-Clark (KMB)", "#2 in Baby Diapers, Tissue", "~14% Top Customer", "35.8%", "14.2%",
         "14.5% (Pulp Vulnerable)"]
    ]
    for i, row_data in enumerate(peer_rows):
        for j, val in enumerate(row_data):
            peer_table.cell(i + 1, j).paragraphs[0].text = val

    format_table(peer_table, [1.6, 1.5, 1.2, 0.9, 0.9, 0.8],
                 [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                  WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT])

    # --------------------------------------------------------------------------
    # MODULE 3: CORPORATE EVOLUTION, GOVERNANCE & CAPITAL ALLOCATION
    # --------------------------------------------------------------------------
    add_h1("3. Corporate Evolution, Governance & Capital Allocation Track Record")

    add_h2("3.1 Chronological Historical Audit & Corporate DNA")
    add_p(
        "Founded in Cincinnati, Ohio in 1837 by candlemaker William Procter and soapmaker James Gamble, P&G's cultural DNA was built on chemical innovation, rigorous market research, and branded consumer communication. In 1879, the launch of Ivory Soap demonstrated the power of standardized purity and national advertising. In 1931, advertising executive Neil McElroy established P&G's iconic 'brand management system,' institutionalizing internal brand competition and operational decentralization.")
    add_p(
        "Throughout the post-WWII era, P&G invented core household categories: Tide in 1946 (first synthetic heavy-duty detergent), Crest in 1955 (first ADA-recognized fluoridated dentifrice), and Pampers in 1961 (mass-market disposable diapers). In 2005, P&G acquired The Gillette Company for $57 billion, securing global dominance in male and female wet shaving.")
    add_p(
        "Between 2014 and 2017, recognizing conglomerate bloat and declining capital efficiency, P&G executed a transformative restructuring, divesting over 100 non-core brands (including the $12.5 billion Coty beauty transaction) to refocus exclusively on 10 high-margin, daily-use product categories. Under CEOs David Taylor (2015–2021) and Jon Moeller (2021–2026), P&G decentralized management into five SBUs, accelerating organic sales growth and operating margins. On July 29, 2026, P&G announced that long-time COO Shailesh G. Jejurikar would succeed Jon Moeller as Chairman and CEO effective August 1, 2026, ensuring seamless operational continuity.")

    add_h2("3.2 Ownership Structure & Governance Architecture")
    add_p(
        "P&G is 100% publicly held with a single-class common share capital structure listed on the NYSE. Institutional ownership stands at ~65%–70%, led by major index asset managers:")

    # Table 4: Ownership Structure
    own_table = doc.add_table(rows=5, cols=4)
    own_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    own_table.autofit = False

    own_headers = ["Institutional Shareholder / Insider", "Share Count (M)", "Ownership Stake (%)",
                   "Investment Mandate / Alignment"]
    for j, h in enumerate(own_headers):
        own_table.cell(0, j).paragraphs[0].text = h

    own_rows = [
        ["The Vanguard Group, Inc.", "218.5 M", "9.40%", "Passive Index / Long-Term Institutional Fiduciary"],
        ["BlackRock, Inc. (Institutional)", "167.3 M", "7.20%", "Passive Index / Quantitative Institutional Core"],
        ["State Street Corporation", "104.6 M", "4.50%", "Institutional Custody & Asset Management"],
        ["Executive Officers & Directors (Aggregate)", "12.8 M", "0.55%",
         "Executive Stock Guidelines (CEO mandated 8x base salary)"]
    ]
    for i, row_data in enumerate(own_rows):
        for j, val in enumerate(row_data):
            own_table.cell(i + 1, j).paragraphs[0].text = val

    format_table(own_table, [2.2, 1.1, 1.2, 2.4],
                 [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT])

    add_p("", space_after=3)
    add_h2("3.3 Capital Allocation Track Record")
    add_p(
        "P&G's capital allocation framework is highly disciplined, prioritizing: (1) organic capital expenditures at 4.0%–5.0% of net sales, (2) consistent dividend payments (increased for 70 consecutive years since 1956; paid for 136 consecutive years), and (3) programmatic share repurchases ($5.0B in FY2026). Over the past three fiscal years, P&G has returned over $46 billion of cash to shareowners. Large-scale dilutive M&A has been strictly curtailed in favor of bolt-on capability acquisitions, preserving high ROIC.")

    # --------------------------------------------------------------------------
    # MODULE 4: BALANCE SHEET FORTITUDE, SOLVENCY & DUPONT PRODUCTIVITY
    # --------------------------------------------------------------------------
    add_h1("4. Balance Sheet Fortitude, Solvency & DuPont Productivity")

    add_h2("4.1 Comprehensive Financial Leverage Ledger")
    add_p(
        "To eliminate artificial credit distortion, total debt is computed using the comprehensive credit standard: Short-Term Debt + Long-Term Debt + Capitalized Operating Leases (ASC 842 / IFRS 16).")

    # Table 5: Solvency Ledger
    solv_table = doc.add_table(rows=8, cols=5)
    solv_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    solv_table.autofit = False

    solv_headers = ["Balance Sheet Metric (USD Millions)", "FY2026", "FY2025", "FY2024",
                    "Credit Trend & Audit Diagnosis"]
    for j, h in enumerate(solv_headers):
        solv_table.cell(0, j).paragraphs[0].text = h

    solv_rows = [
        ["Short-Term Debt & Current Portion", "$11,296", "$10,500", "$9,850",
         "Active commercial paper & maturing bond tranches"],
        ["Long-Term Debt (Notes & Bonds)", "$24,800", "$23,750", "$23,200",
         "Fixed-rate institutional debt ladders (USD & EUR)"],
        ["Capitalized Operating Lease Liabilities", "$1,150", "$1,150", "$1,150",
         "Right-of-Use warehouse & logistics obligations"],
        ["Total Comprehensive Financial Debt", "$37,246", "$35,400", "$34,200",
         "Controlled expansion (+4.4% CAGR; Aa3/AA- rated)"],
        ["(-) Cash & Cash Equivalents", "$9,942", "$9,556", "$8,750", "Strong operational cash buffer"],
        ["(=) Net Financial Debt", "$27,304", "$25,844", "$25,450", "Extremely stable net leverage posture"],
        ["Total Shareholder Equity", "$50,500", "$48,500", "$47,000", "Equity base net of multi-billion share buybacks"]
    ]
    for i, row_data in enumerate(solv_rows):
        for j, val in enumerate(row_data):
            solv_table.cell(i + 1, j).paragraphs[0].text = val

    format_table(solv_table, [2.3, 1.0, 1.0, 1.0, 1.6],
                 [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                  WD_ALIGN_PARAGRAPH.LEFT])

    add_p("", space_after=3)
    add_h2("4.2 Solvency Targets & Credit Clearance Horizons")
    add_p(
        "The Debt Clearance Horizon (Total Debt / Operating Cash Flow) measures the number of years required to extinguish all interest-bearing debt from operational cash generation:")

    # Table 6: Credit Horizons
    cred_table = doc.add_table(rows=4, cols=5)
    cred_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    cred_table.autofit = False

    cred_headers = ["Leverage & Clearance Metric", "FY2026", "FY2025", "FY2024", "Risk Threshold Audit"]
    for j, h in enumerate(cred_headers):
        cred_table.cell(0, j).paragraphs[0].text = h

    cred_rows = [
        ["Total Debt / Shareholder Equity (D/E)", "0.74x", "0.73x", "0.73x", "Conservative (< 1.50x Threshold)"],
        ["Operating Cash Flow (OCF Baseline)", "$19,556 M", "$17,800 M", "$16,900 M", "High-velocity cash engine"],
        ["Debt Clearance Horizon (Total Debt / OCF)", "1.90 Yrs", "1.99 Yrs", "2.02 Yrs",
         "SAFE (Substantially below 4.0x Warning Flag)"]
    ]
    for i, row_data in enumerate(cred_rows):
        for j, val in enumerate(row_data):
            cred_table.cell(i + 1, j).paragraphs[0].text = val

    format_table(cred_table, [2.3, 1.0, 1.0, 1.0, 1.6],
                 [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                  WD_ALIGN_PARAGRAPH.LEFT])

    add_p("", space_after=3)
    add_h2("4.3 The 3-Step DuPont Asset Productivity Vector")
    add_p(
        "Decomposing Return on Equity (ROE) confirms that P&G's 31.88% return is driven by operating margin excellence and high asset turnover, rather than artificial financial leverage:")

    # Table 7: DuPont Table
    dup_table = doc.add_table(rows=5, cols=5)
    dup_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    dup_table.autofit = False

    dup_headers = ["DuPont Component Layer", "FY2026", "FY2025", "FY2024", "DuPont Vector Diagnostic"]
    for j, h in enumerate(dup_headers):
        dup_table.cell(0, j).paragraphs[0].text = h

    dup_rows = [
        ["(1) Net Profit Margin (%)", "18.51%", "19.09%", "17.70%",
         "Operating Efficiency Core (Pricing power defense)"],
        ["(2) Asset Turnover Ratio (x)", "0.68x", "0.67x", "0.69x", "Asset Velocity Core (High inventory turn)"],
        ["(3) Equity Multiplier (Total Assets / Equity)", "2.54x", "2.58x", "2.60x",
         "Moderate Financial Leverage Layer"],
        ["(=) Return on Equity (ROE = 1 x 2 x 3)", "31.88%", "33.20%", "31.66%", "Pristine economic productivity"]
    ]
    for i, row_data in enumerate(dup_rows):
        for j, val in enumerate(row_data):
            dup_table.cell(i + 1, j).paragraphs[0].text = val

    format_table(dup_table, [2.3, 1.0, 1.0, 1.0, 1.6],
                 [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                  WD_ALIGN_PARAGRAPH.LEFT])

    add_p("", space_after=3)
    add_h2("4.4 Tangible Asset Substance & Impairment Audit")
    add_p(
        "Total Assets of $128.50 billion include $40.80B of Goodwill and $21.60B of Intangibles ($62.40B total, representing 48.56% of total assets). These balances stem largely from the 2005 Gillette acquisition. In FY2024, P&G recorded a non-cash pre-tax impairment of $1.30B ($1.0B after-tax) on the Gillette indefinite-lived intangible asset to reflect currency devaluations and razor unit volume adjustments. Deducting intangibles from equity yields a Tangible Book Value of -$11.90 billion. This negative tangible book value is standard for mature, high-ROIC consumer monopolies that continuously return excess capital through dividends and buybacks rather than retaining commoditized physical assets.")

    # --------------------------------------------------------------------------
    # MODULE 5: EARNINGS QUALITY & CASH FLOW VELOCITY
    # --------------------------------------------------------------------------
    add_h1("5. Earnings Quality, Cash Flow Velocity & Capital Efficiency")

    add_h2("5.1 Owner's Earnings Reconciliation Ledger")
    add_p(
        "Owner's Earnings represents the true economic cash flow that can be extracted from the enterprise without impairing its competitive perimeter. In P&G's case, Maintenance CapEx is audited at 90.0% of Noncash D&A:")

    # Table 8: Owner's Earnings
    oe_table = doc.add_table(rows=6, cols=5)
    oe_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    oe_table.autofit = False

    oe_headers = ["Cash Generation Metric (USD Millions)", "FY2026", "FY2025", "FY2024", "Multi-Year Average / Trend"]
    for j, h in enumerate(oe_headers):
        oe_table.cell(0, j).paragraphs[0].text = h

    oe_rows = [
        ["Net Income (Attributable to P&G)", "$16,100", "$16,100", "$14,879", "$15,693 M (High stability)"],
        ["(+) Depreciation & Amortization (D&A)", "$3,160", "$2,847", "$2,750", "$2,919 M (Non-cash charge)"],
        ["(-) Maintenance CapEx (90% of D&A)", "-$2,844", "-$2,562", "-$2,475", "-$2,627 M (Defensive reinvestment)"],
        ["(=) Owner's Earnings (OE)", "$16,416", "$16,385", "$15,154", "$15,985 M (Normalized Cash Flow)"],
        ["Owner's Earnings Conversion Ratio (OE / NI)", "101.96%", "101.77%", "101.85%",
         "101.86% (Pristine Cash Conversion)"]
    ]
    for i, row_data in enumerate(oe_rows):
        for j, val in enumerate(row_data):
            oe_table.cell(i + 1, j).paragraphs[0].text = val

    format_table(oe_table, [2.3, 1.0, 1.0, 1.0, 1.6],
                 [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                  WD_ALIGN_PARAGRAPH.LEFT])

    add_p("", space_after=3)
    add_h2("5.2 Working Capital Velocity & Reinvestment Dynamics")
    add_p(
        "P&G operates with a negative Cash Conversion Cycle (-17.5 days in FY2026), meaning its supply chain operations are partially funded by suppliers via extended trade payables:")

    # Table 9: Working Capital Velocity
    wc_table = doc.add_table(rows=5, cols=5)
    wc_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    wc_table.autofit = False

    wc_headers = ["Operational Velocity Metric", "FY2026", "FY2025", "FY2024", "Core Forensic Diagnostic"]
    for j, h in enumerate(wc_headers):
        wc_table.cell(0, j).paragraphs[0].text = h

    wc_rows = [
        ["Gross Profit Margin (%)", "50.20%", "51.20%", "50.40%", "5Y Sigma: 1.67% (Exceptional Pricing Power)"],
        ["Capital Intensity Ratio (CapEx / OCF)", "19.03%", "19.66%", "19.75%",
         "Capital Light (< 20% OCF required for CapEx)"],
        ["Days Sales Outstanding (DSO)", "25.8 Days", "26.1 Days", "26.5 Days",
         "Rapid cash collection from retail partners"],
        ["Cash Conversion Cycle (DIO + DSO - DPO)", "-17.5 Days", "-18.2 Days", "-19.0 Days",
         "Negative CCC: [55.4 + 25.8 - 98.7 = -17.5 Days]"]
    ]
    for i, row_data in enumerate(wc_rows):
        for j, val in enumerate(row_data):
            wc_table.cell(i + 1, j).paragraphs[0].text = val

    format_table(wc_table, [2.3, 1.0, 1.0, 1.0, 1.6],
                 [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                  WD_ALIGN_PARAGRAPH.LEFT])

    # --------------------------------------------------------------------------
    # MODULE 6: ECONOMIC MOAT DURABILITY & 5-PILLAR QUALITY SCORING
    # --------------------------------------------------------------------------
    add_h1("6. Economic Moat Durability, Anti-Fragility & 5-Pillar Quality Scoring")

    add_h2("6.1 5-Pillar Structural Defense Matrix")
    add_p(
        "To evaluate franchise longevity and moat defensibility, each structural pillar is evaluated on an objective 1 to 5 integer scale:")

    # Table 10: 5-Pillar Matrix
    moat_table = doc.add_table(rows=6, cols=4)
    moat_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    moat_table.autofit = False

    moat_headers = ["Pillar Dimension", "Score (1-5)", "Underlying Forensic Evidence", "Institutional Audit Verdict"]
    for j, h in enumerate(moat_headers):
        moat_table.cell(0, j).paragraphs[0].text = h

    moat_rows = [
        ["Pillar 1: Balance Sheet Fortitude", "3 / 5",
         "Total Debt = $37.25B; Net Debt = $27.30B; Debt Clearance Horizon = 1.90 Yrs; Aa3/AA- credit.",
         "Standard leverage, comfortable debt coverage."],
        ["Pillar 2: Pricing Power & Lock-In", "4 / 5",
         "5Y GPM Standard Deviation = 1.67%; passed multi-year inflation shocks with minimal volume churn.",
         "High brand stickiness and category leadership."],
        ["Pillar 3: ROIC & Reinvestment Track Record", "4 / 5",
         "5-Year Average ROIC = 20.48% (NOPAT / Invested Capital), top decile of global consumer staples.",
         "Substantial spread over 7.0% estimated WACC."],
        ["Pillar 4: Owner's Cash Conversion Efficiency", "4 / 5",
         "OCF / Net Income averages 1.15x–1.21x; negative Cash Conversion Cycle (-17.5 days).",
         "Predictable cash realization; minimal CapEx drag."],
        ["Pillar 5: 10-Year Moat Defense & Franchise Longevity", "4 / 5",
         "Scale distribution across 180+ countries, $9.1B annual ad spend, dominant global market shares.",
         "Impervious to single-competitor capital entry."]
    ]
    for i, row_data in enumerate(moat_rows):
        for j, val in enumerate(row_data):
            moat_table.cell(i + 1, j).paragraphs[0].text = val

    format_table(moat_table, [1.8, 0.8, 2.7, 1.6],
                 [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT])

    add_p("", space_after=3)
    add_h2("6.2 Circuit Breaker Audit & Quality Score Calculation")
    add_bullet("Circuit Breaker Audit: ",
               "PASSED. All five pillars scored >= 2, confirming zero structural insolvency or existential obsolescence flaws.")
    add_bullet("5-Pillar Score Vector: ", "[P1: 3, P2: 4, P3: 4, P4: 4, P5: 4] | 5-Pillar Sum = 19 / 25.")
    add_bullet("Quality Score Lookup: ", "Sum 19 maps directly to Quality_Score = 0.7500 (75.00%).")
    add_bullet("Asset Categorization: ",
               "GOOD ASSET (Score 60.0% – 79.9%). High-quality consumer monopoly with stable competitive perimeter.")

    add_h2("6.3 The 10-Year Terminal Failure Vector ('The Kill Shot')")
    add_p(
        "The primary existential threat to P&G's business model is algorithmic retail disintermediation and automated e-commerce private-label substitution. As retail transactions shift to digital auto-replenishment ecosystems (Amazon, Walmart+), algorithms programmed to optimize retail margins could default replenishment to proprietary private-label detergents, diapers, and paper goods. If P&G's brand equity fails to prompt consumers to explicitly override private-label defaults, its traditional physical end-cap shelf dominance will erode, triggering structural pricing power compression.")

    # --------------------------------------------------------------------------
    # MODULE 7: ABSOLUTE INTRINSIC VALUATION
    # --------------------------------------------------------------------------
    add_h1("7. Absolute Intrinsic Valuation (The Enduring 'Private Owner' Engine)")

    add_h2("7.1 Valuation Architecture & ROIC-Tiered Hurdle Mechanics")
    add_p(
        "The valuation model evaluates P&G as an enduring private enterprise whose value equals the present capitalized value of its future Owner's Earnings plus net liquid assets:")
    add_bullet("ROIC Tier Matrix: ",
               "With a 5-Year Average ROIC of 20.48% (>= 20.0%), P&G qualifies for Tier 1: Terminal EV/OE Multiple of 13.33x (Terminal Yield Hurdle Y_target = 7.50% / 0.0750).")
    add_bullet("Sustainable Growth Rate (g): ",
               "P&G is non-cyclical (Is_Cyclical_Asset = false) and exceeds the 8.0% ROIC floor. Sustainable Owner's Earnings growth rate g is established at 4.00% (0.0400), matching long-term staples volume plus pricing growth.")
    add_bullet("Margin of Safety (MoS) Formula: ",
               "Total_MoS = 0.15 + (0.25 * (1 - 0.7500)) = 0.15 + 0.0625 = 0.2125 (21.25%).")

    add_h2("7.2 Valuation Mechanics & Bridges")
    add_bullet("Baseline Owner's Earnings per Share (OE_0): ", "$15,916.46M / 2,324.433M shares = $6.8475 per share.")
    add_bullet("Projected Year-3 OE per Share (OE_3): ", "OE_3 = $6.8475 * (1 + 0.0400)^3 = $7.7025 per share.")
    add_bullet("Model Enterprise Value per Share (EV_3_Model): ", "EV_3_Model = $7.7025 / 0.0750 = $102.70 per share.")
    add_bullet("Net Cash / Debt per Share: ", "Net Financial Debt = -$27,304M / 2,324.433M shares = -$11.75 per share.")
    add_bullet("Fundamental Intrinsic Value: ", "Fundamental_Value = $102.70 - $11.75 = $90.95 per share.")
    add_bullet("Initial Entry Target (Buy Level): ", "Initial_Entry_Level = $90.95 * (1 - 0.2125) = $71.63 per share.")

    add_h2("7.3 Market-Implied Reverse Valuation (Diagnostic Snapshot)")
    add_bullet("Market-Implied Enterprise Value per Share: ",
               "$144.60 Current Price - (-$11.75 Net Cash) = $156.35 per share.")
    add_bullet("Market-Implied Terminal Yield (Y_implied): ",
               "$7.7025 / $156.35 = 4.93% (Market-Implied Multiple: 20.30x EV/OE).")
    add_bullet("Valuation Diagnostic: ",
               "The market is currently pricing P&G at a 4.93% terminal OE yield (20.30x EV/OE), reflecting a massive flight-to-safety duration premium compared to our private-owner hurdle of 7.50% (13.33x EV/OE).")

    add_h2("7.4 Enduring Valuation Summary Table")

    # Table 11: Valuation Summary
    val_table = doc.add_table(rows=10, cols=3)
    val_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    val_table.autofit = False

    val_headers = ["Valuation Metric & Parameter Layer", "Model Value / Target", "Audit Commentary & Formulation"]
    for j, h in enumerate(val_headers):
        val_table.cell(0, j).paragraphs[0].text = h

    val_rows = [
        ["Normalized Baseline OE Per Share (OE_0)", "$6.85 USD", "FY2026 Normalized OE ($15.92B) / 2,324.43M shares"],
        ["Sustainable Growth Rate (g)", "4.00%", "Mid-single-digit organic volume + pricing compounding"],
        ["Projected Year-3 OE Per Share (OE_3)", "$7.70 USD", "OE_3 = OE_0 * (1 + 0.0400)^3"],
        ["Target Terminal Yield Hurdle (Y_target)", "7.50% (13.33x EV/OE)",
         "Tier 1 ROIC Hurdle (5Y Avg ROIC 20.48% >= 20.0%)"],
        ["Net Cash / Debt Adjustment Per Share", "-$11.75 USD",
         "Total Debt $37.25B minus Cash $9.94B divided by shares"],
        ["Fundamental Intrinsic Value", "$90.95 USD", "EV_3 ($102.70) + Net Debt per share (-$11.75)"],
        ["Applied Margin of Safety (Total MoS)", "21.25%", "Base MoS (15.0%) + Quality Penalty (6.25%)"],
        ["Initial Entry Target (Buy Level)", "$71.63 USD", "Fundamental Value ($90.95) * (1 - 0.2125)"],
        ["Current Market Price (Snapshot)", "$144.60 USD", "Market-Implied Yield: 4.93% (20.30x EV/OE)"]
    ]
    for i, row_data in enumerate(val_rows):
        for j, val in enumerate(row_data):
            val_table.cell(i + 1, j).paragraphs[0].text = val

    format_table(val_table, [2.5, 1.5, 2.9],
                 [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT])

    add_p("", space_after=3)
    add_h2("7.5 Buy-Side Capital Allocation Verdict")
    add_p(
        "The Procter & Gamble Company is an exemplary business franchise exhibiting high return on capital (20.48% ROIC), superior earnings quality (101.9% OE conversion), and an Aa3/AA- balance sheet fortress. However, disciplined value investing dictates that price paid determines investment return. At the current market quotation of $144.60 per share, the market prices P&G at a rich 4.93% Owner's Earnings yield (20.30x EV/OE), representing a 59.0% premium to its Fundamental Intrinsic Value of $90.95 and a 101.9% premium to the disciplined Initial Entry Target of $71.63. The Investment Committee concludes: MAINTAIN PG ON WATCHLIST; DO NOT ALLOCATE CAPITAL AT CURRENT VALUATIONS.")

    # --------------------------------------------------------------------------
    # SAVE DOCUMENT
    # --------------------------------------------------------------------------
    doc.save(output_filename)
    print(f"Document successfully created and saved to: {output_filename}")


if __name__ == "__main__":
    build_report()