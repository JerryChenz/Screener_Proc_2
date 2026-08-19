# -*- coding: utf-8 -*-
"""
================================================================================
EQUITY RESEARCH REPORT GENERATOR: HUALI INDUSTRIAL GROUP (300979.SZ)
STYLE PROFILE: Morgan Stanley Sell-Side Equity Research / Global Consumer & Footwear
================================================================================
"""

import os
from datetime import datetime
import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

# ==========================================
# PALETTE CONSTANTS & DESIGN TOKENS
# ==========================================
# Morgan Stanley / Institutional Research Navy Palette
COLOR_PRIMARY_HEX = "0B2545"    # Institutional Deep Navy
COLOR_SECONDARY_HEX = "134074"  # Slate / Sub-Heading Navy
COLOR_BODY_HEX = "1D2A44"       # Dark Slate Charcoal
COLOR_BG_LIGHT_HEX = "EEF4F8"   # Light Corporate Grey/Blue
COLOR_ZEBRA_HEX = "F6F8FA"      # Subtle Alternating Row Tint
COLOR_BORDER_HEX = "CCD2D9"     # Clean Table Border
COLOR_CALLOUT_HEX = "F0F4F9"    # High-Priority Callout Shading
COLOR_WHITE_HEX = "FFFFFF"

COLOR_PRIMARY_RGB = RGBColor(11, 37, 69)
COLOR_SECONDARY_RGB = RGBColor(19, 64, 116)
COLOR_BODY_RGB = RGBColor(29, 42, 68)
COLOR_WHITE_RGB = RGBColor(255, 255, 255)


# ==========================================
# FORMATTING & XML HELPER FUNCTIONS
# ==========================================

def set_cell_background(cell, hex_color):
    """Sets the background color of a table cell."""
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}" w:val="clear"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=100, bottom=100, left=120, right=120):
    """Sets cell padding in dxa (1 pt = 20 dxa)."""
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


def set_table_borders(table, color=COLOR_BORDER_HEX):
    """Applies clean horizontal institutional borders with open sides."""
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="8" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="10" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def set_font_run(run, font_name="Arial", size_pt=10, bold=False, italic=False, color_rgb=COLOR_BODY_RGB):
    """Enforces standard typography across all paragraphs."""
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color_rgb


def add_p(doc, text="", space_before=0, space_after=4, line_spacing=1.15, align=WD_ALIGN_PARAGRAPH.LEFT,
          bold=False, italic=False, font_size=10, color_rgb=COLOR_BODY_RGB):
    """Inserts a standard body paragraph."""
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = line_spacing
    if text:
        run = p.add_run(text)
        set_font_run(run, "Arial", font_size, bold, italic, color_rgb)
    return p


def add_h1(doc, text):
    """Heading 1: Institutional major section title."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:bottom w:val="single" w:sz="12" w:space="4" w:color="{COLOR_PRIMARY_HEX}"/>'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)
    run = p.add_run(text)
    set_font_run(run, "Arial", 14, bold=True, color_rgb=COLOR_PRIMARY_RGB)
    return p


def add_h2(doc, text):
    """Heading 2: Sub-section heading."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    set_font_run(run, "Arial", 11.5, bold=True, color_rgb=COLOR_SECONDARY_RGB)
    return p


def add_bullet(doc, text, bold_prefix="", space_after=3):
    """Inserts a styled bullet point with bold prefix."""
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.15
    if bold_prefix:
        r_pre = p.add_run(bold_prefix)
        set_font_run(r_pre, "Arial", 9.5, bold=True, color_rgb=COLOR_BODY_RGB)
    if text:
        r_txt = p.add_run(text)
        set_font_run(r_txt, "Arial", 9.5, bold=False, color_rgb=COLOR_BODY_RGB)
    return p


def add_callout_box(doc, title, text_paragraphs):
    """Renders a sell-side Executive Summary callout box."""
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    cell.width = Inches(6.9)

    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{COLOR_CALLOUT_HEX}" w:val="clear"/>')
    tcPr.append(shd)

    borders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:left w:val="single" w:sz="24" w:space="0" w:color="{COLOR_PRIMARY_HEX}"/>'
        f'<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'</w:tcBorders>'
    )
    tcPr.append(borders)
    set_cell_margins(cell, top=130, bottom=130, left=150, right=150)

    p0 = cell.paragraphs[0]
    p0.paragraph_format.space_before = Pt(0)
    p0.paragraph_format.space_after = Pt(4)
    r_title = p0.add_run(title.upper())
    set_font_run(r_title, "Arial", 10.5, bold=True, color_rgb=COLOR_PRIMARY_RGB)

    for t in text_paragraphs:
        p = cell.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.line_spacing = 1.15
        r = p.add_run(t)
        set_font_run(r, "Arial", 9.5, color_rgb=COLOR_BODY_RGB)

    doc.add_paragraph().paragraph_format.space_after = Pt(4)


def format_table(table, col_widths=None, alignments=None):
    """Enforces institutional table formatting with zebra striping and pagination controls."""
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(table, COLOR_BORDER_HEX)
    for r_idx, row in enumerate(table.rows):
        trPr = row._tr.get_or_add_trPr()
        trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        if r_idx == 0:
            trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))

        for c_idx, cell in enumerate(row.cells):
            set_cell_margins(cell, top=80, bottom=80, left=100, right=100)
            if r_idx == 0:
                set_cell_background(cell, COLOR_PRIMARY_HEX)
            else:
                set_cell_background(cell, COLOR_WHITE_HEX if r_idx % 2 == 1 else COLOR_ZEBRA_HEX)

            if col_widths and c_idx < len(col_widths):
                cell.width = col_widths[c_idx]

            for p in cell.paragraphs:
                p.paragraph_format.space_before = Pt(2)
                p.paragraph_format.space_after = Pt(2)
                p.paragraph_format.line_spacing = 1.1
                if alignments and c_idx < len(alignments):
                    p.alignment = alignments[c_idx]
                for run in p.runs:
                    if r_idx == 0:
                        set_font_run(run, "Arial", 8.5, bold=True, color_rgb=COLOR_WHITE_RGB)
                    else:
                        set_font_run(run, "Arial", 8.5, color_rgb=COLOR_BODY_RGB)


# ==========================================
# REPORT BUILDER IMPLEMENTATION
# ==========================================

def build_report(output_filename="Huali_Industrial_300979_Research_Report.docx"):
    doc = Document()

    # Standard 0.8-inch institutional margins
    for section in doc.sections:
        section.top_margin = Inches(0.8)
        section.bottom_margin = Inches(0.8)
        section.left_margin = Inches(0.8)
        section.right_margin = Inches(0.8)

    # Document Header & Title
    p_pre = doc.add_paragraph()
    p_pre.paragraph_format.space_before = Pt(0)
    p_pre.paragraph_format.space_after = Pt(2)
    r_pre = p_pre.add_run("EQUITY RESEARCH | GLOBAL CONSUMER DISCRETIONARY & FOOTWEAR ODM")
    set_font_run(r_pre, "Arial", 8.5, bold=True, color_rgb=COLOR_SECONDARY_RGB)

    p_title = doc.add_paragraph()
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(3)
    r_title = p_title.add_run("Huali Industrial Group (300979.SZ)")
    set_font_run(r_title, "Arial", 20, bold=True, color_rgb=COLOR_PRIMARY_RGB)

    p_sub = doc.add_paragraph()
    p_sub.paragraph_format.space_before = Pt(0)
    p_sub.paragraph_format.space_after = Pt(10)
    r_sub = p_sub.add_run("Best-in-Class Operating Velocity Meets Net Cash Fortress; Initiating Absolute Owner's Earnings Valuation")
    set_font_run(r_sub, "Arial", 11, bold=True, color_rgb=COLOR_SECONDARY_RGB)

    # Key Metadata Table
    current_timestamp = datetime.now().strftime("%B %d, %Y")
    meta_table = doc.add_table(rows=2, cols=2)
    meta_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    meta_widths = [Inches(3.45), Inches(3.45)]

    meta_data = [
        [
            f"TICKER: 300979.SZ / 300979.CH | SECTOR: Footwear ODM/OEM\nHEADQUARTERS: Zhongshan, Guangdong / Operations: Vietnam & Indonesia",
            f"DATE: {current_timestamp} | COVERAGE: Initiation of Coverage\nPROFILE: High-ROIC Compounder / Defensive Net Cash Fortress"
        ],
        [
            f"BUSINESS QUALITY SCORE: 85.00% [Asset Tier: GREAT]\nCAPITAL PRODUCTIVITY: 5-Year Average ROIC of 21.82% (Top Decile)",
            f"BALANCE SHEET FORTRESS: Net Cash of Rmb 7.00 Bn (~Rmb 6.00/sh)\nINTRINSIC VALUE BASELINE: Rmb 46.65/sh (3Y Forward Target)"
        ]
    ]

    for r_idx, row in enumerate(meta_table.rows):
        for c_idx, cell in enumerate(row.cells):
            cell.width = meta_widths[c_idx]
            set_cell_background(cell, COLOR_BG_LIGHT_HEX)
            set_cell_margins(cell, top=80, bottom=80, left=100, right=100)
            cell.text = meta_data[r_idx][c_idx]
            for p in cell.paragraphs:
                p.paragraph_format.space_before = Pt(1)
                p.paragraph_format.space_after = Pt(1)
                p.paragraph_format.line_spacing = 1.15
                for run in p.runs:
                    set_font_run(run, "Arial", 8.5, color_rgb=COLOR_BODY_RGB)

    set_table_borders(meta_table, COLOR_BORDER_HEX)
    doc.add_paragraph().paragraph_format.space_after = Pt(6)

    # Executive Summary Callout
    add_callout_box(
        doc,
        "Executive Investment Thesis & Key Takeaways",
        [
            "The Global Scale & High-Margin ODM Champion: Huali Industrial Group is the world's second-largest athletic footwear manufacturer by volume (>220mn pairs/year). Deep integration with tier-1 global brands (Nike, Deckers/HOKA, On Running, New Balance, Puma, and Adidas) under an engineered ODM framework provides immense sticky switching costs and superior pricing resilience.",
            "Balance Sheet Fortress with Supernormal Capital Efficiency: Huali operates with Rmb ~7.0bn in surplus net cash (Rmb 6.00/share), zero long-term debt, and a cash conversion horizon of just 0.22 years. The business generates industry-leading ROIC (5-year average of 21.82%), sustained ROE of ~20%, and an Owner's Earnings conversion rate of >105%.",
            "First-Principles Intrinsic Value Framework: Modeling a 3-year holding horizon at a conservative 5.0% steady-state growth rate and a 7.5% terminal yield hurdle (13.33x EV/OE exit multiple), combined with Rmb 6.00/share net cash, yields a 3-Year Fair Intrinsic Value of Rmb 46.65. Applying an 85.00% Quality Score (3.0% margin-of-safety penalty), our Standard Entry Price is Rmb 28.39, with a Strong Margin-of-Safety Buy Trigger at Rmb 25.07."
        ]
    )

    # ==========================================
    # MODULE 1: BUSINESS MODEL & OPERATIONAL ARCHITECTURE
    # ==========================================
    add_h1(doc, "1. Business Model & Operational Architecture (What, Why, Who & How)")

    add_h2(doc, "1.1 Technical Capabilities & Value-Add Systems (What is Delivered)")
    add_p(doc,
          "Huali is not a commoditized contract manufacturer; it functions as a deeply integrated co-creator and strategic ODM platform across the athletic footwear lifecycle. The company bridges early-stage 2D/3D industrial design, proprietary chemical compounding, rapid tooling, and multi-hub manufacturing:")
    add_bullet(doc,
               "Operates physically segregated R&D and design centers for strategic key accounts (Nike, Deckers, On, Adidas), guaranteeing strict intellectual property protection and dedicated design capacity.",
               "Dedicated Brand R&D Hubs: ")
    add_bullet(doc,
               "Utilizes 3D computer-aided modeling, VR fitting, laser sintering 3D printing, and high-precision multi-axis CNC tooling to compress prototyping cycles from weeks to several days.",
               "Digital Prototyping & Precision Tooling: ")
    add_bullet(doc,
               "Integrates supercritical foaming, customized EVA/PU elastomeric compounding, automated robotic stitchers, and precision cold-cement bonding across more than 180 controlled assembly steps.",
               "Advanced Chemical & Assembly Processes: ")

    add_h2(doc, "1.2 Revenue Architecture by Product Category (Revenue Mix)")
    add_p(doc, "Revenues are almost exclusively derived from athletic and performance footwear manufacturing:")

    tbl_rev = doc.add_table(rows=5, cols=4)
    tbl_rev_widths = [Inches(2.2), Inches(1.3), Inches(1.1), Inches(2.3)]
    tbl_rev_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    rev_rows = [
        ["Product Segment", "FY2024 Revenue (Rmb Bn)", "Mix (%)", "Strategic Positioning & Margin Profile"],
        ["Athletic & Casual Footwear", "21.09", "87.83%", "Core cash generator; performance running, training, and athleisure"],
        ["Outdoor Boots & Specialized", "1.28", "5.31%", "Higher ASP segment; complex waterproofing and technical builds"],
        ["Sports Sandals / Casual & Other", "1.65", "6.86%", "Counter-cyclical summer volume; balances plant line capacity"],
        ["Total / Consolidated", "24.01", "100.00%", "227mn pairs shipped; #2 global market position"]
    ]
    for r_idx, row in enumerate(tbl_rev.rows):
        for c_idx, cell in enumerate(row.cells):
            cell.text = rev_rows[r_idx][c_idx]
    format_table(tbl_rev, tbl_rev_widths, tbl_rev_aligns)
    doc.add_paragraph().paragraph_format.space_after = Pt(4)

    add_h2(doc, "1.3 Resolving Tier-1 Brand Supply Friction (Why it Matters)")
    add_p(doc,
          "Global athletic brands face four major operational bottlenecks: (1) accelerating consumer product cycles vs. elongated OEM lead times; (2) rising mid-sole tech complexity vs. fragmented supplier quality; (3) escalating labor costs vs. margin defense; and (4) single-region geopolitical risk. Huali addresses these frictions via:")
    add_bullet(doc,
               "Massive, dense manufacturing clusters in Northern Vietnam and Central Java (Indonesia) yield unit labor and overhead costs significantly lower than Chinese coastal and fragmented regional peers.",
               "Scale & Geographic Cost Arbitrage: ")
    add_bullet(doc,
               "First-pass yield and shipping acceptance rates consistently exceed 98.5%, with On-Time In-Full (OTIF) rates near 100%, protecting client marketing and commercial launch calendars.",
               "Execution & Quality Assurance: ")
    add_bullet(doc,
               "Proprietary mold development and line customization create switching frictions; retooling to a competitor requires 6-9 months of recertification and unhedged stockout risks.",
               "Substantial Customer Lock-In: ")

    add_h2(doc, "1.4 Client Portfolio & Monetization Framework (Who & How)")
    add_bullet(doc,
               "Nike/Converse (World #1), Deckers (rapid scaling of HOKA; stable UGG franchise), VF Corp (Vans/Timberland), and Puma.",
               "Anchor Client Base: ")
    add_bullet(doc,
               "On Running, New Balance, Asics, Lululemon, and Adidas. Adidas and On Running represent key incremental volume drivers as multi-factory capacity ramps.",
               "High-Growth Growth Vectors: ")
    add_p(doc,
          "Monetization & Flow of Goods: Operating under an FOB cost-plus margin structure, raw material procurement is driven by firm customer orders. Key input prices are negotiated directly between brand clients and suppliers, insulating Huali from commodity swings. Production is coordinated via trading hubs in Hong Kong/Zhongshan, produced in Vietnam/Indonesia, and shipped directly to client distribution networks worldwide.")

    # ==========================================
    # MODULE 2: INDUSTRY ARCHITECTURE & COMPETITIVE DYNAMICS
    # ==========================================
    add_h1(doc, "2. Industry Structure, Value Chain Profit Pools & Peer Benchmarking")

    add_h2(doc, "2.1 Addressable Market & Secular Growth Drivers (TAM)")
    add_p(doc,
          "The global athletic footwear retail market exceeds USD 150bn, translating into an ex-factory manufacturing TAM of USD 55-65bn. We forecast a 2024-2030 CAGR of 5.0%-6.5%, driven by structural tailwinds: secular athleisure adoption, expanding performance road/trail running participation, and market share gains by disruptive challenger brands.")

    add_h2(doc, "2.2 Value Chain Profit Pool Mapping (Where Economic Rent Resides)")
    add_p(doc, "The athletic footwear value chain exhibits clear profit polarization, with leading scale ODMs capturing defensible economics:")

    tbl_pool = doc.add_table(rows=5, cols=5)
    tbl_pool_widths = [Inches(1.5), Inches(1.3), Inches(1.0), Inches(1.0), Inches(2.1)]
    tbl_pool_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    pool_rows = [
        ["Segment", "Key Participants", "Typ. Gross Margin", "Typ. Net Margin", "Economic Moat Characteristics"],
        ["Upstream Petrochemicals", "Textile & polymer suppliers", "15% - 20%", "4% - 8%", "Commoditized; cyclical price exposure"],
        ["Tier-1 Scale ODMs", "Huali, Feng Tay, Yue Yuen", "24% - 27%", "13% - 16%", "High Moat; customized tooling, client lock-in, ROIC >20%"],
        ["Tier-2/3 Subcontractors", "Low-end vulcanized makers", "10% - 15%", "2% - 5%", "Low Moat; lack technical R&D; margin compression"],
        ["Downstream Brand Owners", "Nike, Deckers, On, Adidas", "45% - 55%", "8% - 15%", "Brand Equity; absorbs marketing and inventory risks"]
    ]
    for r_idx, row in enumerate(tbl_pool.rows):
        for c_idx, cell in enumerate(row.cells):
            cell.text = pool_rows[r_idx][c_idx]
    format_table(tbl_pool, tbl_pool_widths, tbl_pool_aligns)
    doc.add_paragraph().paragraph_format.space_after = Pt(4)

    add_h2(doc, "2.3 Peer Positioning Matrix (Competitive Landscape)")

    tbl_peer = doc.add_table(rows=6, cols=5)
    tbl_peer_widths = [Inches(1.2), Inches(1.1), Inches(1.0), Inches(1.5), Inches(2.1)]
    tbl_peer_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT]

    peer_rows = [
        ["Company", "Ticker", "Global Share", "Core Anchor Clients", "Competitive Differentiation"],
        ["Huali Industrial", "300979.SZ", "11% - 14%", "Nike, HOKA, On, Puma", "Industry-leading net margins (13-16%), superior cost agility"],
        ["Yue Yuen Group", "0551.HK", "15% - 18%", "Nike, Adidas, Asics", "Largest scale, but burdened by Pou Sheng retail operations"],
        ["Feng Tay", "9910.TW", "9% - 11%", "Nike (>80% of revenue)", "Industry benchmark R&D; high customer concentration risk"],
        ["Stella International", "1836.HK", "3% - 5%", "Luxury / Fashion athletic", "High ASPs; lower volume scalability vs. pure-play athletic"],
        ["Lai Yih Group", "6890.TW", "4% - 6%", "Adidas, HOKA, Converse", "Early Indonesia mover; fast ramp, but smaller total capacity"]
    ]
    for r_idx, row in enumerate(tbl_peer.rows):
        for c_idx, cell in enumerate(row.cells):
            cell.text = peer_rows[r_idx][c_idx]
    format_table(tbl_peer, tbl_peer_widths, tbl_peer_aligns)
    doc.add_paragraph().paragraph_format.space_after = Pt(4)

    # ==========================================
    # MODULE 3: CORPORATE EVOLUTION & GOVERNANCE
    # ==========================================
    add_h1(doc, "3. Corporate Evolution, Governance & Shareholder Alignment")

    add_h2(doc, "3.1 Chronological Development & Strategic Milestones")
    add_p(doc,
          "Phase 1: Inception and DNA Building (1980s-2004): Founder Chang Tsung-yuan established footwear manufacturing roots in Taiwan before relocating operations to Guangdong, China. In September 2004, Zhongshan Huali was incorporated, guided by rigorous lean-manufacturing controls.")
    add_p(doc,
          "Phase 2: Aggressive Vietnam Scaling & Tier-1 Onboarding (2005-2017): Anticipating the exhaustion of China's low-cost demographic dividend, Huali strategically shifted greenfield capacity to Northern Vietnam (Thanh Hoa, Ninh Binh). This enabled the group to secure major tier-1 supplier accreditations for Converse, Vans, and Puma.")
    add_p(doc,
          "Phase 3: Restructuring, A-Share IPO & Multi-Hub Footprint (2018-Present): Following corporate restructuring, Huali listed on the Shenzhen ChiNext board in April 2021, raising Rmb 3.9bn. Management preserved zero bank debt through the 2022-2023 industry destocking cycle while diversifying production hubs into Indonesia and Sichuan, successfully securing Adidas and On Running contracts.")

    add_h2(doc, "3.2 Shareholding Structure & Alignment Audit")

    tbl_gov = doc.add_table(rows=4, cols=4)
    tbl_gov_widths = [Inches(2.2), Inches(1.5), Inches(1.1), Inches(2.1)]
    tbl_gov_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    gov_rows = [
        ["Shareholder Entity", "Type", "Ownership (%)", "Governance & Control Summary"],
        ["Hong Kong Junyao Co., Ltd.", "Offshore Corporate (Parent)", "84.85%", "100% owned by the Chang family holding vehicle"],
        ["Zhongshan Hongting Investment", "Domestic Management ESOP", "2.63%", "Key management equity participation vehicle"],
        ["A-Share Public Float", "Public Institutional / Retail", "12.52%", "Institutional liquidity float"]
    ]
    for r_idx, row in enumerate(tbl_gov.rows):
        for c_idx, cell in enumerate(row.cells):
            cell.text = gov_rows[r_idx][c_idx]
    format_table(tbl_gov, tbl_gov_widths, tbl_gov_aligns)
    doc.add_paragraph().paragraph_format.space_after = Pt(4)
    add_p(doc,
          "Governance Assessment: The Chang family holds ~87.48% aggregate voting control with zero founder share pledges. Management maintains a disciplined shareholder distribution policy, returning ~70% of annual net income via dividends (generating a 5.5%-6.5% dividend yield), aligning controlling and minority interests.")

    # ==========================================
    # MODULE 4: BALANCE SHEET FORTITUDE & LEVERAGE
    # ==========================================
    add_h1(doc, "4. Balance Sheet Fortitude, Solvency Audit & DuPont Analysis")

    add_h2(doc, "4.1 Comprehensive Solvency Ledger")
    add_p(doc, "Auditing Huali's balance sheet under total debt obligations (including capitalized IFRS 16 / ASC 842 leases):")

    tbl_debt = doc.add_table(rows=8, cols=4)
    tbl_debt_widths = [Inches(2.7), Inches(1.3), Inches(1.3), Inches(1.6)]
    tbl_debt_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT]

    debt_rows = [
        ["Capital Structure & Liquidity Ledger (Rmb Bn)", "FY2023", "FY2024", "FY2025"],
        ["Short-Term Debt & Current Portion of L-T Debt", "0.41", "0.52", "0.56"],
        ["Long-Term Debt & Bonds Payable", "0.00", "0.00", "0.00"],
        ["Capitalized Operating Leases (IFRS 16)", "0.21", "0.27", "0.29"],
        ["Comprehensive Total Debt", "0.62", "0.79", "0.85"],
        ["(-) Cash, Cash Equivalents & Liquid Investments", "6.43", "8.14", "7.85"],
        ["Net Debt / (Net Cash Position)", "(5.81)", "(7.36)", "(7.00)"],
        ["Total Equity Attributable to Shareholders", "14.49", "16.43", "17.25"]
    ]
    for r_idx, row in enumerate(tbl_debt.rows):
        for c_idx, cell in enumerate(row.cells):
            cell.text = debt_rows[r_idx][c_idx]
    format_table(tbl_debt, tbl_debt_widths, tbl_debt_aligns)
    doc.add_paragraph().paragraph_format.space_after = Pt(4)

    add_h2(doc, "4.2 Credit Horizon & Solvency Coverage")

    tbl_horizon = doc.add_table(rows=4, cols=4)
    tbl_horizon_widths = [Inches(2.7), Inches(1.3), Inches(1.3), Inches(1.6)]
    tbl_horizon_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT]

    horizon_rows = [
        ["Solvency Coverage Ratios", "FY2023", "FY2024", "FY2025"],
        ["Debt-to-Equity Ratio (Total Debt / Equity)", "4.31%", "4.78%", "4.93%"],
        ["Operating Cash Flow (OCF, Rmb Bn)", "3.69", "4.62", "3.85"],
        ["Debt Payoff Horizon (Total Debt / OCF, Years)", "0.17x", "0.17x", "0.22x"]
    ]
    for r_idx, row in enumerate(tbl_horizon.rows):
        for c_idx, cell in enumerate(row.cells):
            cell.text = horizon_rows[r_idx][c_idx]
    format_table(tbl_horizon, tbl_horizon_widths, tbl_horizon_aligns)
    doc.add_paragraph().paragraph_format.space_after = Pt(4)
    add_p(doc,
          "Solvency Verdict: With a debt payoff horizon of 0.22 years (well below the 4.0-year distress threshold) and Rmb 7.0bn in surplus net cash, Huali's balance sheet operates with exceptional defensive strength.")

    add_h2(doc, "4.3 3-Step DuPont Asset Productivity Decomposition")

    tbl_dupont = doc.add_table(rows=5, cols=5)
    tbl_dupont_widths = [Inches(1.8), Inches(1.1), Inches(1.1), Inches(1.1), Inches(1.8)]
    tbl_dupont_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    dupont_rows = [
        ["DuPont Metric", "FY2023", "FY2024", "FY2025", "Operational Driver"],
        ["(1) Net Profit Margin", "15.91%", "16.00%", "12.84%", "Product mix shifts & high-margin customer onboarding"],
        ["(2) Asset Turnover", "1.23x", "1.21x", "1.16x", "Modular plant layout and rapid line changeover agility"],
        ["(3) Equity Multiplier", "1.13x", "1.21x", "1.24x", "Minimal financial leverage; un-levered operational quality"],
        ["(=) Return on Equity (ROE)", "22.09%", "23.38%", "18.59%", "High-quality, operations-driven capital compounding"]
    ]
    for r_idx, row in enumerate(tbl_dupont.rows):
        for c_idx, cell in enumerate(row.cells):
            cell.text = dupont_rows[r_idx][c_idx]
    format_table(tbl_dupont, tbl_dupont_widths, tbl_dupont_aligns)
    doc.add_paragraph().paragraph_format.space_after = Pt(4)

    add_h2(doc, "4.4 Tangible Asset Substance Audit")
    add_p(doc,
          "Goodwill and Intangibles Audit: As of FY2025, Huali carries zero goodwill (0.0% of total assets). Intangibles stand at Rmb 0.58bn (2.7% of total assets), consisting entirely of long-term land-use rights in Vietnam and Indonesia. Tangible Book Value constitutes 96.6% of equity, confirming an asset base free of acquisition premiums.")

    # ==========================================
    # MODULE 5: EARNINGS QUALITY & CASH FLOW
    # ==========================================
    add_h1(doc, "5. Earnings Quality, Cash Flow Velocity & Working Capital")

    add_h2(doc, "5.1 Owner's Earnings & True Free Cash Generation")
    add_p(doc,
          "Using our Owner's Earnings model (OE = Net Income + D&A - Maintenance CapEx estimated at 70% of D&A) to strip out accounting accruals:")

    tbl_oe = doc.add_table(rows=6, cols=5)
    tbl_oe_widths = [Inches(2.3), Inches(1.1), Inches(1.1), Inches(1.1), Inches(1.3)]
    tbl_oe_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT]

    oe_rows = [
        ["Cash Metric (Rmb Bn)", "FY2023", "FY2024", "FY2025", "3-Year Avg"],
        ["Net Income Attributable to Parent", "3.20", "3.84", "3.21", "3.42"],
        ["(+) Depreciation & Amortization (D&A)", "0.64", "0.74", "0.82", "0.74"],
        ["(-) Maintenance CapEx (at 70% of D&A)", "0.45", "0.52", "0.57", "0.51"],
        ["(=) True Owner's Earnings (OE)", "3.39", "4.06", "3.45", "3.64"],
        ["Owner's Earnings Conversion (OE / NI)", "106.00%", "105.78%", "107.70%", "106.44%"]
    ]
    for r_idx, row in enumerate(tbl_oe.rows):
        for c_idx, cell in enumerate(row.cells):
            cell.text = oe_rows[r_idx][c_idx]
    format_table(tbl_oe, tbl_oe_widths, tbl_oe_aligns)
    doc.add_paragraph().paragraph_format.space_after = Pt(4)

    add_h2(doc, "5.2 Working Capital Cycle & Operational Velocity")

    tbl_velo = doc.add_table(rows=5, cols=5)
    tbl_velo_widths = [Inches(2.0), Inches(1.1), Inches(1.1), Inches(1.1), Inches(1.6)]
    tbl_velo_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    velo_rows = [
        ["Operating Metric", "FY2023", "FY2024", "FY2025", "Analytical Diagnostic"],
        ["Consolidated Gross Margin", "25.59%", "26.47%", "24.80%", "5-year standard deviation of 0.83% reflects robust pricing"],
        ["CapEx Intensity (CapEx / OCF)", "26.11%", "34.27%", "48.03%", "Indonesia expansion drove temporary CapEx inflection"],
        ["Days Inventory Outstanding (DIO)", "58.2 Days", "56.4 Days", "58.5 Days", "Back-to-back procurement minimizes raw material holding"],
        ["Cash Conversion Cycle (CCC)", "53.2 Days", "51.8 Days", "54.5 Days", "Sustained ~50-55 days; minimal working capital drag"]
    ]
    for r_idx, row in enumerate(tbl_velo.rows):
        for c_idx, cell in enumerate(row.cells):
            cell.text = velo_rows[r_idx][c_idx]
    format_table(tbl_velo, tbl_velo_widths, tbl_velo_aligns)
    doc.add_paragraph().paragraph_format.space_after = Pt(4)

    # ==========================================
    # MODULE 6: STRATEGIC ECONOMIC MOAT & LONGEVITY
    # ==========================================
    add_h1(doc, "6. Strategic Economic Moat, Durability & Quality Scoring")

    add_h2(doc, "6.1 Four-Pillar Structural Defense Audit")

    tbl_moat = doc.add_table(rows=5, cols=4)
    tbl_moat_widths = [Inches(1.8), Inches(1.0), Inches(1.4), Inches(2.7)]
    tbl_moat_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT]

    moat_rows = [
        ["Evaluation Pillar", "Score (1-5)", "Moat Rating", "Empirical Supporting Evidence"],
        ["1. Customer Switching Costs", "4 / 5", "High Switching Friction", "Integrated R&D hubs and shared tooling; 6-9 month qualification barriers"],
        ["2. Unit Economics & Scale", "5 / 5", "Wide Scale Advantage", ">220mn annual capacity; unmatched factory cluster efficiency in Vietnam/Indonesia"],
        ["3. Competitive Advantage Period", "4 / 5", "10+ Year Durability", "Performance running construction cannot be fully automated; high barrier to entry"],
        ["4. Anti-Fragility & Fortitude", "4 / 5", "High Balance Sheet Fortitude", "Rmb 7.0bn net cash reserve; counter-cyclical capex deployment across cycles"]
    ]
    for r_idx, row in enumerate(tbl_moat.rows):
        for c_idx, cell in enumerate(row.cells):
            cell.text = moat_rows[r_idx][c_idx]
    format_table(tbl_moat, tbl_moat_widths, tbl_moat_aligns)
    doc.add_paragraph().paragraph_format.space_after = Pt(4)

    add_h2(doc, "6.2 Business Quality Scoring & Rating")
    add_bullet(doc, "Pillar Raw Score: 4 + 5 + 4 + 4 = 17 / 20 points", "Raw Moat Score: ")
    add_bullet(doc, "Normalized Score: (17 / 20) * 100% = 85.00% (0.8500)", "Business Quality Score: ")
    add_bullet(doc, "GREAT ASSET (Criteria: Quality Score >= 80.0%)", "Asset Categorization: ")

    add_h2(doc, "6.3 10-Year Key Structural Risk (The Kill Shot)")
    add_p(doc,
          "Structural Risk Vector: The primary existential risk is a coordinated tariff shock from major Western consumer markets on Southeast Asian manufacturing (e.g., elimination of GSP preferences), combined with sustained market share deterioration at anchor clients (e.g., Nike or Deckers).")
    add_bullet(doc, "2.0 / 5.0 (Low-to-moderate; mitigated by ongoing Indonesian capacity diversification and customer broadening).",
               "Structural Vulnerability Score: ")

    # ==========================================
    # MODULE 7: INTRINSIC VALUATION & ACTION MATRIX
    # ==========================================
    add_h1(doc, "7. First-Principles Absolute Valuation & Action Price Matrix")

    add_h2(doc, "7.1 Margin-of-Safety Penalty Audit")
    add_p(doc, "To ensure valuation conservatism, we link the required discount rate directly to the Quality Score (85.00%):")
    add_bullet(doc, "20.0% maximum discount rate penalty cap", "Max MoS Penalty Cap: ")
    add_bullet(doc, "(1 - 0.8500) * 20.0% = 3.00% (0.0300) upward hurdle adjustment", "Calculated MoS Penalty: ")

    add_h2(doc, "7.2 Valuation Model Parameters")

    tbl_inp = doc.add_table(rows=7, cols=4)
    tbl_inp_widths = [Inches(2.3), Inches(1.2), Inches(1.5), Inches(1.9)]
    tbl_inp_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT]

    inp_rows = [
        ["Model Input Parameter", "Value", "Unit / Metric", "Source & Modeling Logic"],
        ["Baseline Owner's Earnings (OE_0)", "3,073.47", "Rmb Million", "FY2025 cash flow from operations adjusted for maintenance capex"],
        ["Diluted Shares Outstanding", "1,167.00", "Million Shares", "Current total diluted share capital"],
        ["Baseline OE Per Share", "2.6337", "Rmb / Share", "Rmb 3,073.47mn / 1,167.00mn shares"],
        ["Net Cash Per Share (Support Floor)", "6.00", "Rmb / Share", "Rmb ~7.00bn net cash / 1,167mn shares; liquid defensive buffer"],
        ["Sustainable Growth Rate (g)", "5.00%", "Percentage (0.0500)", "Conservative 3-year CAGR ceiling for cyclical ODM"],
        ["Target Terminal Exit Yield (Y_target)", "7.50%", "Percentage (0.0750)", "Corresponds to a 13.33x EV/OE multiple for a Tier-1 high-ROIC compounder"]
    ]
    for r_idx, row in enumerate(tbl_inp.rows):
        for c_idx, cell in enumerate(row.cells):
            cell.text = inp_rows[r_idx][c_idx]
    format_table(tbl_inp, tbl_inp_widths, tbl_inp_aligns)
    doc.add_paragraph().paragraph_format.space_after = Pt(4)

    add_h2(doc, "7.3 3-Year Value Bridge Mechanics")
    add_p(doc, "Applying our first-principles valuation bridge over a 3-year holding horizon (n = 3):")
    add_bullet(doc, "OE_3 = OE_0 * (1 + g)^3 = Rmb 2.6337 * (1 + 0.05)^3 = Rmb 3.0488 / share", "Year 3 Owner's Earnings: ")
    add_bullet(doc, "EV_3 = OE_3 / Y_target = Rmb 3.0488 / 0.075 = Rmb 40.65 / share (13.33x EV/OE)", "Year 3 Enterprise Value: ")
    add_bullet(doc, "Equity Value_3 = EV_3 + Net Cash = Rmb 40.65 + Rmb 6.00 = Rmb 46.65 / share", "Year 3 Intrinsic Equity Value: ")
    add_p(doc,
          "Core Valuation Bridge Equation: (Year 3 OE Rmb 3.0488 / 7.50% Exit Hurdle) + Rmb 6.00 Net Cash = Rmb 46.65/share 3-Year Forward Target Value.")

    add_h2(doc, "7.4 Action Target Price Matrix")
    add_p(doc,
          "Action entry tiers are derived by discounting the Rmb 46.65 Year-3 intrinsic equity value at [Base Hurdle + 3.00% MoS Penalty]: Target Entry Price = 46.65 / (1 + Adjusted Hurdle)^3.")

    tbl_act = doc.add_table(rows=6, cols=6)
    tbl_act_widths = [Inches(1.4), Inches(0.9), Inches(0.8), Inches(1.0), Inches(1.1), Inches(1.7)]
    tbl_act_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    act_rows = [
        ["Action Trigger Tier", "Base Hurdle", "MoS Penalty", "Adjusted Hurdle", "Buy Limit Price", "Institutional Allocation Guidance"],
        ["Strong Margin-of-Safety Buy", "20.0%", "+3.0%", "23.0%", "Rmb 25.07", "Deep Value Strike Zone; asymmetric upside; Aggressive Overweight"],
        ["Standard Value Entry", "15.0%", "+3.0%", "18.0%", "Rmb 28.39", "Attractive risk-adjusted entry; Solid compounder return profile"],
        ["Fair Value Anchor", "10.0%", "+3.0%", "13.0%", "Rmb 32.33", "Balanced risk/reward; captures underlying earnings compounding"],
        ["Full Valuation / Trim Level", "4.0%", "+3.0%", "7.0%", "Rmb 38.08", "Expected IRR compresses below cost of capital; initiate trimming"],
        ["Extreme Premium / Exit Level", "0.0%", "+3.0%", "3.0%", "Rmb 42.69", "Multiple overshoots fair intrinsic value; Complete divestment"]
    ]
    for r_idx, row in enumerate(tbl_act.rows):
        for c_idx, cell in enumerate(row.cells):
            cell.text = act_rows[r_idx][c_idx]
    format_table(tbl_act, tbl_act_widths, tbl_act_aligns)
    doc.add_paragraph().paragraph_format.space_after = Pt(6)

    # 4. Save Document
    doc.save(output_filename)
    print(f"Institutional Research Report successfully generated and saved to: {output_filename}")


if __name__ == "__main__":
    build_report()