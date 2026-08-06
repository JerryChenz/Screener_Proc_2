import sys
import os
from datetime import datetime
import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import parse_xml, OxmlElement
from docx.oxml.ns import nsdecls, qn

# ==========================================
# COLOR PALETTE CONSTANTS
# ==========================================
HEX_PRIMARY = "102C57"  # Deep Navy
HEX_SECONDARY = "35598E"  # Slate Blue
HEX_BODY = "282828"  # Charcoal
HEX_BG_LIGHT = "F4F6F9"  # Light Grey
HEX_ZEBRA = "F9FAFB"  # Very Light Grey
HEX_BORDER = "D1D5DB"  # Soft Grey
HEX_CALLOUT_BG = "F0F4F8"  # Callout Background
HEX_WHITE = "FFFFFF"  # Pure White

COLOR_PRIMARY = RGBColor(16, 44, 87)
COLOR_SECONDARY = RGBColor(53, 89, 142)
COLOR_BODY = RGBColor(40, 40, 40)
COLOR_MUTED = RGBColor(100, 100, 100)


# ==========================================
# XML HELPER FUNCTIONS
# ==========================================
def set_cell_background(cell, hex_color):
    """Sets the background color of a table cell."""
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=100, bottom=100, left=120, right=120):
    """Sets inner padding for a table cell in dxa (1 pt = 20 dxa)."""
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


def set_cell_borders(cell, top=None, bottom=None, left=None, right=None):
    """Sets borders for an individual table cell."""
    tcPr = cell._tc.get_or_add_tcPr()
    borders = parse_xml(f'<w:tcBorders {nsdecls("w")}/>')

    for side, border in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        if border:
            val = border.get('val', 'single')
            sz = border.get('sz', '4')
            space = border.get('space', '0')
            color = border.get('color', 'auto')
            b_xml = parse_xml(
                f'<w:{side} {nsdecls("w")} w:val="{val}" w:sz="{sz}" w:space="{space}" w:color="{color}"/>')
            borders.append(b_xml)
        else:
            b_xml = parse_xml(f'<w:{side} {nsdecls("w")} w:val="none"/>')
            borders.append(b_xml)

    tcPr.append(borders)


def make_row_cant_split(row):
    """Prevents a table row from splitting across a page break."""
    trPr = row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))


def make_row_header(row):
    """Marks a row as a repeating table header on subsequent pages."""
    trPr = row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))


# ==========================================
# TYPOGRAPHY & PARAGRAPH HELPERS
# ==========================================
def set_font(run, font_name="Arial", size_pt=10, bold=False, italic=False, color_rgb=COLOR_BODY):
    """Applies font formatting to a paragraph run."""
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = color_rgb


def add_p(doc, text="", space_after=4, line_spacing=1.15, align=WD_ALIGN_PARAGRAPH.LEFT):
    """Adds a standardized body paragraph."""
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = line_spacing
    if text:
        run = p.add_run(text)
        set_font(run, "Arial", 10, False, False, COLOR_BODY)
    return p


def add_h1(doc, text):
    """Adds Heading 1 (Primary Accent, 15pt Bold, single bottom border)."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True

    run = p.add_run(text)
    set_font(run, "Arial", 15, True, False, COLOR_PRIMARY)

    # Add bottom border via XML
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="4" w:color="{HEX_PRIMARY}"/></w:pBdr>')
    pPr.append(pBdr)
    return p


def add_h2(doc, text):
    """Adds Heading 2 (Secondary Accent, 12.5pt Bold)."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True

    run = p.add_run(text)
    set_font(run, "Arial", 12.5, True, False, COLOR_SECONDARY)
    return p


def add_h3(doc, text):
    """Adds Heading 3 (Primary Accent, 10.5pt Bold)."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True

    run = p.add_run(text)
    set_font(run, "Arial", 10.5, True, False, COLOR_PRIMARY)
    return p


def add_bullet(doc, bold_prefix, text):
    """Adds a styled bullet point with bold prefix."""
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.15

    run_pre = p.add_run(bold_prefix + " ")
    set_font(run_pre, "Arial", 10, True, False, COLOR_BODY)

    run_txt = p.add_run(text)
    set_font(run_txt, "Arial", 10, False, False, COLOR_BODY)
    return p


def add_callout_box(doc, text, title="EXECUTIVE STRATEGIC SUMMARY"):
    """Adds a full-width callout box with a thick 3pt left primary accent border."""
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False

    cell = tbl.cell(0, 0)
    cell.width = Inches(6.9)

    set_cell_background(cell, HEX_CALLOUT_BG)
    set_cell_margins(cell, top=140, bottom=140, left=180, right=180)

    left_border = {'val': 'single', 'sz': '24', 'color': HEX_PRIMARY}  # 3pt
    set_cell_borders(cell, left=left_border)

    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(4)
    run_t = p.add_run(title + "\n")
    set_font(run_t, "Arial", 10.5, True, False, COLOR_PRIMARY)

    run_b = p.add_run(text)
    set_font(run_b, "Arial", 9.5, False, False, COLOR_BODY)

    make_row_cant_split(tbl.rows[0])

    # Empty paragraph after table for spacing
    add_p(doc, "", space_after=6)


def format_table(tbl, col_widths, col_alignments):
    """Formats an entire table with header styling, zebra striping, borders, and margins."""
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False

    for i, row in enumerate(tbl.rows):
        make_row_cant_split(row)
        if i == 0:
            make_row_header(row)

        for j, cell in enumerate(row.cells):
            cell.width = Inches(col_widths[j])
            set_cell_margins(cell, top=100, bottom=100, left=120, right=120)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

            # Formatting borders
            border_bottom = {'val': 'single', 'sz': '4', 'color': HEX_BORDER}
            border_top = {'val': 'single', 'sz': '4', 'color': HEX_BORDER} if i > 0 else None
            set_cell_borders(cell, top=border_top, bottom=border_bottom)

            # Header Row
            if i == 0:
                set_cell_background(cell, HEX_PRIMARY)
                for p in cell.paragraphs:
                    p.alignment = col_alignments[j]
                    for r in p.runs:
                        set_font(r, "Arial", 9, True, False, RGBColor(255, 255, 255))
            else:
                # Alternating Zebra
                bg_color = HEX_ZEBRA if i % 2 == 1 else HEX_WHITE
                set_cell_background(cell, bg_color)
                for p in cell.paragraphs:
                    p.alignment = col_alignments[j]
                    for r in p.runs:
                        set_font(r, "Arial", 9, False, False, COLOR_BODY)


# ==========================================
# REPORT BUILDER FUNCTION
# ==========================================
def build_report(output_filename="0981_HK_Equity_Research_Report.docx"):
    doc = Document()

    # 1. Page Margins
    sections = doc.sections
    for s in sections:
        s.top_margin = Inches(0.8)
        s.bottom_margin = Inches(0.8)
        s.left_margin = Inches(0.8)
        s.right_margin = Inches(0.8)

    # 2. Main Title & Subtitle
    p_title = doc.add_paragraph()
    p_title.paragraph_format.space_after = Pt(2)
    r_title = p_title.add_run("INSTITUTIONAL EQUITY RESEARCH REPORT")
    set_font(r_title, "Arial", 22, True, False, COLOR_PRIMARY)

    p_sub = doc.add_paragraph()
    p_sub.paragraph_format.space_after = Pt(10)
    r_sub = p_sub.add_run("SEMICONDUCTOR MANUFACTURING INTERNATIONAL CORPORATION (0981.HK)")
    set_font(r_sub, "Arial", 11, True, False, COLOR_SECONDARY)

    # 3. Header Metadata Container Table
    meta_tbl = doc.add_table(rows=2, cols=2)
    meta_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    meta_widths = [3.45, 3.45]
    meta_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT]

    timestamp_str = datetime.utcnow().strftime("%Y-%m-%d %H:%M UTC")

    row0 = meta_tbl.rows[0]
    p00 = row0.cells[0].paragraphs[0]
    r00_k = p00.add_run("Target Entity: ")
    set_font(r00_k, "Arial", 9, True, False, COLOR_PRIMARY)
    r00_v = p00.add_run("SMIC (0981.HK / 688981.SH)")
    set_font(r00_v, "Arial", 9, False, False, COLOR_BODY)

    p01 = row0.cells[1].paragraphs[0]
    r01_k = p01.add_run("Report Timestamp: ")
    set_font(r01_k, "Arial", 9, True, False, COLOR_PRIMARY)
    r01_v = p01.add_run(f"{timestamp_str}")
    set_font(r01_v, "Arial", 9, False, False, COLOR_BODY)

    row1 = meta_tbl.rows[1]
    p10 = row1.cells[0].paragraphs[0]
    r10_k = p10.add_run("Sector / Industry: ")
    set_font(r10_k, "Arial", 9, True, False, COLOR_PRIMARY)
    r10_v = p10.add_run("Semiconductors & Pure-Play Foundry")
    set_font(r10_v, "Arial", 9, False, False, COLOR_BODY)

    p11 = row1.cells[1].paragraphs[0]
    r11_k = p11.add_run("Quality Score / Moat: ")
    set_font(r11_k, "Arial", 9, True, False, COLOR_PRIMARY)
    r11_v = p11.add_run("60.00% (GOOD) / High Switching Costs & Sovereign Lock")
    set_font(r11_v, "Arial", 9, False, False, COLOR_BODY)

    for r in meta_tbl.rows:
        make_row_cant_split(r)
        for cell in r.cells:
            set_cell_background(cell, HEX_BG_LIGHT)
            set_cell_margins(cell, top=80, bottom=80, left=100, right=100)
            set_cell_borders(cell, top={'val': 'single', 'sz': '2', 'color': HEX_BORDER},
                             bottom={'val': 'single', 'sz': '2', 'color': HEX_BORDER},
                             left={'val': 'single', 'sz': '2', 'color': HEX_BORDER},
                             right={'val': 'single', 'sz': '2', 'color': HEX_BORDER})

    add_p(doc, "", space_after=6)

    # 4. Executive Callout Box
    add_callout_box(
        doc,
        "SMIC operates as the central sovereign silicon manufacturing engine for Mainland China, benefiting from extreme "
        "customer switching costs and state capital protection. However, its long-term economic performance is severely "
        "constrained by ultra-heavy capital intensity (CapEx/OCF of 2.54x), low asset velocity, and trade-control restrictions "
        "on advanced EUV/DUV photolithography tools. While generating $2.76B in FY2025 Owner's Earnings, the business absorbs "
        "virtually all cash flow into greenfield fab construction, yielding a low ROE (3.20%) and negative organic FCF. "
        "Intrinsic valuation indicates a risk-adjusted Standard Entry target of 14.78 HKD (implied 28.0% hurdle), requiring "
        "a patient, disciplined entry stance for long-term investors.",
        title="EXECUTIVE STRATEGIC SUMMARY & AUDIT VERDICT"
    )

    # ==========================================
    # MODULE 1: BUSINESS MODEL & OPERATIONAL ARCHITECTURE
    # ==========================================
    add_h1(doc, "1. Business Model & Operational Architecture")

    add_h2(doc, "Core Product & Service Lineup")
    add_p(doc,
          "Semiconductor Manufacturing International Corporation (SMIC) is Mainland China's largest pure-play wafer "
          "foundry, providing comprehensive integrated circuit (IC) manufacturing services on 200mm (8-inch) and 300mm "
          "(12-inch) silicon substrates. The operational service stack spans multiple distinct technology node generations:")

    add_bullet(doc, "Pure-Play Wafer Fabrication:",
               "Full-scale fabrication across trailing mature nodes (0.35µm down to 28nm) and "
               "advanced FinFET/multi-patterning process platforms (N+1 and N+2 7nm-class equivalents).")
    add_bullet(doc, "Specialty Process Technologies:",
               "Customized manufacturing platforms including Bipolar-CMOS-DMOS (BCD) for power "
               "management, Embedded Non-Volatile Memory (eNVM), High-Voltage Display Drivers (HV), "
               "RF/Mixed-Signal, and CMOS Image Sensors (CIS).")
    add_bullet(doc, "Turnkey Ecosystem Enablers:",
               "Integrated mask-making (reticle fabrication), Multi-Project Wafer (MPW) shuttle runs, "
               "standard cell and IP library verification, and backend multi-chip packaging support via OSAT partners.")

    add_h2(doc, "Revenue Mix & Application Breakdown")
    add_p(doc,
          "In FY2025, SMIC achieved total revenues of $9,326.4 Million USD (+16.2% YoY). Wafer foundry services generated the vast "
          "majority of top-line cash flow, with auxiliary services providing complementary ecosystem margin.")

    rev_tbl = doc.add_table(rows=5, cols=4)
    rev_widths = [2.2, 1.4, 1.3, 2.0]
    rev_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    headers_rev = ["Business Division / Segment", "FY2025 Revenue ($M)", "Revenue Mix (%)", "Strategic Role & Driver"]
    for j, h in enumerate(headers_rev):
        rev_tbl.rows[0].cells[j].paragraphs[0].text = h

    data_rev = [
        ["Wafer Foundry Services", "$8,796.4M", "94.31%", "Core volume driver; 9.697M 8-inch equiv. wafers shipped"],
        ["Other Business (Mask/IP/Testing)", "$530.0M", "5.69%", "Ecosystem enablement & design tape-out fees"],
        ["Consumer & Mobile Applications", "$6,295.0M", "67.49%",
         "Smartphones, IoT, consumer ICs (High volume / Price sensitive)"],
        ["Auto, Industrial & Smart Home", "$3,031.4M", "32.51%",
         "Specialty BCD, PMIC, automotive grade chipsets (High margin)"]
    ]

    for i, row_data in enumerate(data_rev):
        row_cells = rev_tbl.rows[i + 1].cells
        for j, val in enumerate(row_data):
            row_cells[j].paragraphs[0].text = val

    format_table(rev_tbl, rev_widths, rev_aligns)
    add_p(doc, "", space_after=4)

    add_h2(doc, "Economic Utility & Customer Pain Points Solved")
    add_bullet(doc, "Geopolitical Supply Chain Decoupling:",
               "Mainland Chinese fabless chip designers face escalating foreign export "
               "controls and potential exclusion from global foundries. SMIC offers an onshore "
               "manufacturing platform shielded from international compliance friction.")
    add_bullet(doc, "Mature-Node Capacity Scarcity:",
               "Global industrial and automotive OEMs face recurring supply shortages for trailing-node "
               "power management ICs (PMICs) and microcontrollers. SMIC's massive mature-node capacity "
               "guarantees reliable volume allocation.")
    add_bullet(doc, "High NRE & Tape-Out Costs:",
               "Fabless startups encounter prohibitive Non-Recurring Engineering (NRE) costs. SMIC's "
               "standardized Process Design Kits (PDKs) and shuttle services lower the capital barrier to commercial tape-outs.")

    # ==========================================
    # MODULE 2: INDUSTRY ARCHITECTURE & VALUE CHAIN
    # ==========================================
    add_h1(doc, "2. Industry Architecture & Value Chain")

    add_p(doc,
          "The global semiconductor foundry market reached $164.7 Billion in 2025 and is projected to expand at a 5.8% CAGR to $273.8 Billion "
          "by 2035. Growth is driven by AI/HPC server expansion, automotive electrification, and sovereign supply chain localization.")

    add_h2(doc, "Value Chain Profit Pool Mapping")
    add_p(doc,
          "Profit concentration across the semiconductor value chain is highly asymmetric, exhibiting steep 'Mountains' of structural monopoly "
          "and commoditized 'Valleys' of cost competition.")

    vp_tbl = doc.add_table(rows=5, cols=4)
    vp_widths = [1.8, 1.5, 1.4, 2.2]
    vp_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    headers_vp = ["Value Chain Node", "Economic Topology", "Avg Gross Margin", "Pricing Power & Defensive Moat"]
    for j, h in enumerate(headers_vp):
        vp_tbl.rows[0].cells[j].paragraphs[0].text = h

    data_vp = [
        ["EDA & Upstream IP", "Mountain (Monopoly)", "70.0% - 80.0%", "Irreproducible IP; Synopsys/Cadence duopoly"],
        ["Lithography Tools (ASML)", "Mountain (Monopoly)", "50.0% - 55.0%",
         "Absolute EUV monopoly; extreme technological moat"],
        ["Leading-Edge Foundry", "Mountain (Oligopoly)", "50.0% - 55.0%", "TSMC dominance; sub-3nm scaling moats"],
        ["Mature-Node Foundry", "Valley (Commoditized)", "18.0% - 25.0%",
         "SMIC/UMC/GFS level; cyclical capacity price wars"]
    ]

    for i, row_data in enumerate(data_vp):
        row_cells = vp_tbl.rows[i + 1].cells
        for j, val in enumerate(row_data):
            row_cells[j].paragraphs[0].text = val

    format_table(vp_tbl, vp_widths, vp_aligns)
    add_p(doc, "", space_after=4)

    add_h2(doc, "Competitive Landscape & Market Shares")
    add_p(doc,
          "In the global pure-play foundry arena, TSMC maintains an overwhelming revenue monopoly on leading-edge logic, while SMIC "
          "has solidified its position as the world's third-largest pure-play foundry and Mainland China's undisputed market leader.")

    mkt_tbl = doc.add_table(rows=6, cols=4)
    mkt_widths = [2.0, 1.3, 1.5, 2.1]
    mkt_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT]

    headers_mkt = ["Foundry Competitor", "Global Market Share", "Node Focus", "Strategic Positioning"]
    for j, h in enumerate(headers_mkt):
        mkt_tbl.rows[0].cells[j].paragraphs[0].text = h

    data_mkt = [
        ["TSMC (2330.TW)", "72.0%", "Sub-3nm to Mature", "Absolute industry leader; AI/HPC monopoly"],
        ["Samsung Foundry", "6.5%", "3nm GAA to Mature", "Leading-edge challenger; IDM scale"],
        ["SMIC (0981.HK)", "5.0%", "28nm+ & N+1/N+2", "China sovereign champion; domestic scale leader"],
        ["UMC (2303.TW)", "4.0%", "22nm - 90nm Mature", "Specialty logic & yield optimization"],
        ["GlobalFoundries (GFS)", "3.3%", "12nm - 90nm Specialty", "US/EU defense & RF-SOI specialist"]
    ]

    for i, row_data in enumerate(data_mkt):
        row_cells = mkt_tbl.rows[i + 1].cells
        for j, val in enumerate(row_data):
            row_cells[j].paragraphs[0].text = val

    format_table(mkt_tbl, mkt_widths, mkt_aligns)
    add_p(doc, "", space_after=4)

    # ==========================================
    # MODULE 3: CORPORATE BIOGRAPHY & GOVERNANCE
    # ==========================================
    add_h1(doc, "3. Corporate Biography & Governance")

    add_h2(doc, "Chronological Narrative Biography")
    add_p(doc,
          "Founded in Shanghai in 2000 by veteran semiconductor executive Richard Chang (Zhang Rujing), SMIC was established to bridge China's "
          "critical deficit in domestic silicon fabrication. Operating initially as a venture-backed, internationalized foundry, SMIC built out "
          "its initial 200mm fabs in Shanghai's Zhangjiang Hi-Tech Park. In March 2004, SMIC listed on the HKEX (0981.HK) and NYSE, raising $1.8B "
          "to fund its transition into 300mm wafer manufacturing.")

    add_p(doc,
          "This rapid expansion triggered intense legal friction with market leader TSMC. A landmark trade secrets lawsuit concluded in a 2009 settlement "
          "requiring SMIC to pay $200M in cash and grant TSMC an 8-10% equity stake, prompting founder Richard Chang's resignation. State-backed entities "
          "subsequently stepped in to recapitalize the business. Datang Telecom and the National Integrated Circuit Industry Investment Fund ('Big Fund') "
          "consolidated major equity stakes, transforming SMIC into a national state-capitalized champion.")

    add_p(doc,
          "In October 2017, SMIC appointed Dr. Liang Mong Song as Co-CEO alongside Dr. Zhao Haijun, accelerating R&D progression from 28nm to 14nm FinFET "
          "mass production within two years. SMIC voluntarily delisted from the NYSE in 2019 and executed a historic STAR Market dual-listing in Shanghai in "
          "July 2020 (688981.SH), raising RMB 53.2B ($7.6B). In December 2020, the US Department of Commerce placed SMIC on the Entity List, restricting "
          "access to Extreme Ultraviolet (EUV) lithography tools. SMIC subsequently redirected its massive annual CapEx toward mature-node dominance (28nm+) "
          "and multi-patterning DUV process innovation (N+1/N+2), establishing itself as China's indispensable semiconductor backbone.")

    add_h2(doc, "Governance Architecture & Shareholding")
    add_p(doc,
          "SMIC operates under a mixed-ownership model without a single natural controlling shareholder. Control is held through central state-owned "
          "enterprises and state guidance funds.")

    gov_tbl = doc.add_table(rows=5, cols=4)
    gov_widths = [2.5, 1.5, 1.2, 1.7]
    gov_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    headers_gov = ["Major Shareholder Entity", "Entity Classification", "Equity Stake (%)", "Board Representation"]
    for j, h in enumerate(headers_gov):
        gov_tbl.rows[0].cells[j].paragraphs[0].text = h

    data_gov = [
        ["CICT / Datang Telecom", "Central SOE (Central SASAC)", "14.10%", "Non-Executive Board Seats"],
        ["National IC Fund (Big Fund I/II)", "State Semiconductor Guidance Fund", "7.80%", "Non-Executive Board Seats"],
        ["HKSCC Nominees Limited", "Public Float (HKEX H-Shares)", "50.20%", "Public Shareholder Float"],
        ["A-Share STAR Market Float", "Domestic A-Share Float (SSE)", "27.90%", "Public Shareholder Float"]
    ]

    for i, row_data in enumerate(data_gov):
        row_cells = gov_tbl.rows[i + 1].cells
        for j, val in enumerate(row_data):
            row_cells[j].paragraphs[0].text = val

    format_table(gov_tbl, gov_widths, gov_aligns)
    add_p(doc, "", space_after=4)

    # ==========================================
    # MODULE 4: BALANCE SHEET FORTITUDE & FINANCIAL LEVERAGE
    # ==========================================
    add_h1(doc, "4. Balance Sheet Fortitude & Financial Leverage")

    add_p(doc,
          "To ensure anti-distortion credit math, financial leverage is evaluated using the Comprehensive Interest-Bearing Debt Rule, integrating "
          "short-term bank debt, long-term bonds/loans, and capitalized IFRS 16 lease liabilities.")

    add_h2(doc, "Core Solvency & Financial Leverage Ledger")

    solv_tbl = doc.add_table(rows=8, cols=5)
    solv_widths = [2.2, 1.1, 1.1, 1.1, 1.4]
    solv_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                   WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    headers_solv = ["Solvency Metric ($M USD)", "FY2023", "FY2024", "FY2025", "Multi-Year Trend Analysis"]
    for j, h in enumerate(headers_solv):
        solv_tbl.rows[0].cells[j].paragraphs[0].text = h

    data_solv = [
        ["Short-Term Debt & Current Portion", "$1,248.0M", "$1,972.1M", "$2,580.4M",
         "Expansion driven by short-term fab working capital lines"],
        ["Long-Term Debt (Bonds/Loans)", "$8,852.0M", "$9,488.9M", "$9,860.2M",
         "State bank loans funding multi-billion mega-fab buildouts"],
        ["Capitalized Lease Liabilities", "$100.0M", "$129.0M", "$149.4M",
         "Stable cleanroom & equipment lease commitments"],
        ["Total Comprehensive Financial Debt", "$10,200.0M", "$11,590.0M", "$12,590.0M",
         "Expanded +23.4% over 2 years to fund capital program"],
        ["(-) Cash & Short-Term Investments", "$6,206.0M", "$6,358.0M", "$5,866.0M",
         "Cash reserves depleted by aggressive CapEx spending"],
        ["Net Financial Debt", "$3,994.0M", "$5,232.0M", "$6,724.0M",
         "Net debt widened +68.4% as CapEx exceeded operating cash flow"],
        ["Total Shareholder Equity", "$20,100.0M", "$20,603.0M", "$21,429.0M",
         "Robust equity buffer backed by state equity injections"]
    ]

    for i, row_data in enumerate(data_solv):
        row_cells = solv_tbl.rows[i + 1].cells
        for j, val in enumerate(row_data):
            row_cells[j].paragraphs[0].text = val

    format_table(solv_tbl, solv_widths, solv_aligns)
    add_p(doc, "", space_after=4)

    add_h2(doc, "Solvency Targets & Credit Horizon")

    cred_tbl = doc.add_table(rows=4, cols=5)
    cred_widths = [2.2, 1.1, 1.1, 1.1, 1.4]
    cred_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                   WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    headers_cred = ["Leverage & Clearance Metric", "FY2023", "FY2024", "FY2025", "Risk Threshold Audit"]
    for j, h in enumerate(headers_cred):
        cred_tbl.rows[0].cells[j].paragraphs[0].text = h

    data_cred = [
        ["Total Debt / Equity (D/E)", "50.75%", "56.25%", "58.75%",
         "Moderate leverage; within healthy foundry boundaries"],
        ["Operating Cash Flow (OCF)", "$3,191.0M", "$3,161.0M", "$3,280.0M",
         "Stable operating cash generation (~$3.2B/yr)"],
        ["Debt Clearance Horizon (Debt/OCF)", "3.20 Years", "3.67 Years", "3.84 Years",
         "ACCEPTABLE (<4.0x threshold, but nearing limit)"]
    ]

    for i, row_data in enumerate(data_cred):
        row_cells = cred_tbl.rows[i + 1].cells
        for j, val in enumerate(row_data):
            row_cells[j].paragraphs[0].text = val

    format_table(cred_tbl, cred_widths, cred_aligns)
    add_p(doc, "", space_after=4)

    add_h2(doc, "3-Step DuPont Asset Productivity Decomposition")
    add_p(doc, "ROE = (Net Income / Revenue) x (Revenue / Total Assets) x (Total Assets / Total Shareholder Equity)")

    dup_tbl = doc.add_table(rows=5, cols=5)
    dup_widths = [2.2, 1.1, 1.1, 1.1, 1.4]
    dup_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                  WD_ALIGN_PARAGRAPH.LEFT]

    headers_dup = ["DuPont Return Layer", "FY2023", "FY2024", "FY2025", "Vector Structural Analysis"]
    for j, h in enumerate(headers_dup):
        dup_tbl.rows[0].cells[j].paragraphs[0].text = h

    data_dup = [
        ["(1) Net Profit Margin (%)", "14.24%", "6.14%", "7.35%",
         "Compressed by high D&A depreciation and mature price pressure"],
        ["(2) Asset Turnover Ratio (x)", "0.1322x", "0.1606x", "0.1780x",
         "Reflects low asset velocity of greenfield fab buildouts"],
        ["(3) Equity Multiplier (x)", "2.378x", "2.427x", "2.445x",
         "Moderate financial leverage cushioning net margin compression"],
        ["(=) Return on Equity (ROE %)", "4.48%", "2.39%", "3.20%",
         "ROE depressed by massive non-operational asset expansion"]
    ]

    for i, row_data in enumerate(data_dup):
        row_cells = dup_tbl.rows[i + 1].cells
        for j, val in enumerate(row_data):
            row_cells[j].paragraphs[0].text = val

    format_table(dup_tbl, dup_widths, dup_aligns)
    add_p(doc, "", space_after=4)

    add_bullet(doc, "Asset Substance & Intangibles Audit:",
               "Combined Goodwill & Net Intangible Assets equal $428.0M USD against $52,270.0M USD "
               "in Total Assets (0.82% concentration). Tangible Book Value Equity Core stands at "
               "$21,001.0M USD (98.0% of shareholder equity), proving that book value is backed entirely "
               "by hard physical cleanrooms and fabrication machinery rather than inflated goodwill.")

    # ==========================================
    # MODULE 5: EARNINGS QUALITY & CASH FLOW
    # ==========================================
    add_h1(doc, "5. Earnings Quality & Cash Flow Physics")

    add_h2(doc, "Revenue-to-Cash Conversion Ledger")
    add_p(doc,
          "Owner's Earnings (OE) isolates the true cash generation capability of the firm: OE = Net Income + D&A - Maintenance CapEx.")

    oe_tbl = doc.add_table(rows=6, cols=5)
    oe_widths = [2.2, 1.1, 1.1, 1.1, 1.4]
    oe_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                 WD_ALIGN_PARAGRAPH.LEFT]

    headers_oe = ["Cash Generation Metric ($M USD)", "FY2023", "FY2024", "FY2025", "Multi-Year Average / Trend"]
    for j, h in enumerate(headers_oe):
        oe_tbl.rows[0].cells[j].paragraphs[0].text = h

    data_oe = [
        ["Net Income (Attributable)", "$902.5M", "$493.0M", "$685.1M", "$693.53M 3-Year Average"],
        ["(+) Noncash D&A", "$2,842.0M", "$3,210.0M", "$3,880.0M",
         "Rapidly expanding due to mega-fab tool installations"],
        ["(-) Estimated Maintenance CapEx", "$1,080.0M", "$1,220.0M", "$1,474.4M",
         "Estimated at 38.0% of Noncash D&A run-rate"],
        ["(=) Owner's Earnings (OE)", "$2,664.5M", "$2,483.0M", "$3,090.7M", "$2,746.07M 3-Year Average"],
        ["OE Conversion Ratio (OE / Net Income)", "2.95x", "5.04x", "4.51x",
         "4.17x Average (Artificially inflated by massive D&A)"]
    ]

    for i, row_data in enumerate(data_oe):
        row_cells = oe_tbl.rows[i + 1].cells
        for j, val in enumerate(row_data):
            row_cells[j].paragraphs[0].text = val

    format_table(oe_tbl, oe_widths, oe_aligns)
    add_p(doc, "", space_after=4)

    add_h2(doc, "Capital Intensity & Working Capital Velocity")

    cap_tbl = doc.add_table(rows=4, cols=5)
    cap_widths = [2.2, 1.1, 1.1, 1.1, 1.4]
    cap_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                  WD_ALIGN_PARAGRAPH.LEFT]

    headers_cap = ["Operational Velocity Metric", "FY2023", "FY2024", "FY2025", "Core Diagnostic Analysis"]
    for j, h in enumerate(headers_cap):
        cap_tbl.rows[0].cells[j].paragraphs[0].text = h

    data_cap = [
        ["Gross Profit Margin (%)", "19.30%", "18.00%", "21.00%", "5Y GPM Std Dev (σ): 8.42% (High cyclicality)"],
        ["Capital Intensity Ratio (CapEx/OCF)", "2.34x", "2.36x", "2.54x",
         "ULTRA-HEAVY / CAPITAL DESTROYER (CapEx >> OCF)"],
        ["Cash Conversion Cycle (CCC)", "148.0 Days", "156.0 Days", "142.0 Days",
         "FY2025 Components: DIO 112d + DSO 58d - DPO 28d"]
    ]

    for i, row_data in enumerate(data_cap):
        row_cells = cap_tbl.rows[i + 1].cells
        for j, val in enumerate(row_data):
            row_cells[j].paragraphs[0].text = val

    format_table(cap_tbl, cap_widths, cap_aligns)
    add_p(doc, "", space_after=4)

    add_p(doc,
          "Forensic Cash Efficiency Diagnostic: SMIC operates an ultra-capital-intensive operating model requiring annual capital expenditures "
          "($8.1B in FY2025) that dwarf operating cash flows ($3.19B). Growth CapEx consumes ~82% of total capital outlays to construct "
          "greenfield 300mm mega-fabs across Shanghai, Beijing, Tianjin, and Shenzhen. Consequently, organic Free Cash Flow to Equity is "
          "structurally negative, forcing perpetual reliance on state equity injections and low-cost sovereign bank credit.")

    # ==========================================
    # MODULE 6: STRATEGIC FRANCHISE MOAT & LONGEVITY
    # ==========================================
    add_h1(doc, "6. Strategic Franchise Moat & Longevity")

    add_h2(doc, "Structural Defense Matrix (1-5 Scoring)")

    moat_tbl = doc.add_table(rows=5, cols=4)
    moat_widths = [2.2, 0.8, 1.7, 2.2]
    moat_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT]

    headers_moat = ["Moat Defense Pillar", "Score", "Moat Vector Mechanism", "Forensic Evaluation"]
    for j, h in enumerate(headers_moat):
        moat_tbl.rows[0].cells[j].paragraphs[0].text = h

    data_moat = [
        ["Customer Lock-In & Switching Costs", "4 / 5", "High Switching Cost Friction",
         "PDK decks & DRC rules bind clients; 12-18 month migration cost"],
        ["Unit Economic Scale Protections", "2 / 5", "Cost Curve Disadvantage",
         "Multi-patterning DUV raises costs vs EUV; mature node price pressure"],
        ["CAP Longevity Perimeter", "3 / 5", "State Sovereign Protection",
         "Protected domestic market share offset by foreign trade restrictions"],
        ["Antifragile Structural Resilience", "3 / 5", "Sovereign Utility Status",
         "Insulated from bankruptcy by state capital; vulnerable to tool embargoes"]
    ]

    for i, row_data in enumerate(data_moat):
        row_cells = moat_tbl.rows[i + 1].cells
        for j, val in enumerate(row_data):
            row_cells[j].paragraphs[0].text = val

    format_table(moat_tbl, moat_widths, moat_aligns)
    add_p(doc, "", space_after=4)

    add_bullet(doc, "Quality Score Calculation:",
               "Total Pillar Score = 12 / 20 -> Quality Score = (12 / 20) x 100% = 60.00%.")
    add_bullet(doc, "Asset Categorization:", "GOOD (Score threshold: 60.0% - 79.9%).")
    add_bullet(doc, "Pricing Power Proof:",
               "Weak to moderate. A 5-year GPM standard deviation of 8.42% confirms that SMIC cannot fully pass "
               "on equipment depreciation or raw material cost inflation during cyclical industry downcycles.")

    add_h2(doc, "The 10-Year Terminal Failure Vector ('The Kill Shot')")
    add_p(doc,
          "Existential Degradation Catalyst (Vulnerability Score: 4/5): Total Upstream Lithography & Spare-Parts Disconnection. "
          "The single most critical failure point for SMIC's business architecture is an absolute supply chain cutoff of foreign-sourced "
          "DUV photolithography spare parts, deep-UV optical consumables, and specialized electronic chemicals before domestic Chinese "
          "toolmakers achieve yield parity. If multilateral export restrictions revoking maintenance licenses for installed ASML, Lam Research, "
          "and Applied Materials equipment are strictly enforced, SMIC's existing fab lines would face progressive operational degradation, "
          "yield collapse, and capacity curtailments over a 3-to-5 year horizon.")

    add_h2(doc, "Investment Business Quality Verdict")
    add_p(doc,
          "Business Quality Categorization: GOOD (Fundamental Quality Score: 60.00%). SMIC operates as an indispensable, sovereign-backed "
          "semiconductor infrastructure utility whose long-term economic returns are constrained by extreme capital intensity and structural yield "
          "disadvantages relative to global peers. While strong customer switching costs and state subsidies shield the firm from competitive "
          "displacement, continuous multi-billion-dollar annual CapEx depresses ROE (3.20%) and generates negative organic free cash flow, "
          "limiting its capacity to create cash value for minority shareholders.")

    # ==========================================
    # MODULE 7: INTRINSIC VALUATION & ACTION PRICE MATRIX
    # ==========================================
    add_h1(doc, "7. Intrinsic Valuation & Action Price Matrix")

    add_h2(doc, "Quality-to-Penalty Translation Audit")
    add_bullet(doc, "Base Quality Score:", "60.00% (Derived from Module 6 Structural Defense Matrix).")
    add_bullet(doc, "Max MoS Penalty Cap:", "20.00% (Hardcoded System Baseline).")
    add_bullet(doc, "MoS Penalty Premium Formula:", "MoS_Penalty_Premium = (1 - Quality_Score) x Max MoS Penalty Cap")
    add_bullet(doc, "Calculated MoS Penalty:", "MoS_Penalty_Premium = (1 - 0.6000) x 20.00% = 8.00%.")

    add_h2(doc, "First-Principles Valuation Inputs")

    val_in_tbl = doc.add_table(rows=6, cols=3)
    val_in_widths = [2.5, 1.8, 2.6]
    val_in_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    headers_val_in = ["Valuation Parameter", "Input Value", "Analytical Rationale & Source"]
    for j, h in enumerate(headers_val_in):
        val_in_tbl.rows[0].cells[j].paragraphs[0].text = h

    data_val_in = [
        ["Baseline Owner's Earnings (OE_0)", "$2,764.30M USD",
         "FY2025 Attributable NOPLAT + D&A - Maint CapEx - WCInv"],
        ["Per Share OE_0 (Market Currency)", "2.71 HKD / Share", "$2,764.30M x 7.80 HKD/USD / 7,954.0M Shares"],
        ["Sustainable OE Growth Rate (g)", "5.50% per annum",
         "Conservative forward CAGR reflecting mature node expansion"],
        ["Investment Horizon (n)", "3 Years", "Standard institutional multi-year compounding period"],
        ["Net Cash Floor Per Share", "-0.80 HKD / Share",
         "(Cash $5,866M - Debt $12,590M - Minority $2,100M) x 7.8 / 7.954B"]
    ]

    for i, row_data in enumerate(data_val_in):
        row_cells = val_in_tbl.rows[i + 1].cells
        for j, val in enumerate(row_data):
            row_cells[j].paragraphs[0].text = val

    format_table(val_in_tbl, val_in_widths, val_in_aligns)
    add_p(doc, "", space_after=4)

    add_h2(doc, "First-Principles Value Bridge")
    add_p(doc, "Compounded Year-3 Owner's Earnings per share (OE_3):")
    add_p(doc, "OE_3 = OE_0 x (1 + g)^3 = 2.71 HKD x (1 + 0.055)^3 = 3.18 HKD / Share")
    add_p(doc,
          "Terminal Value & Expected Intrinsic Equity Value per share at Year 3 (10.0% Terminal Yield / 10x EV/OE multiple):")
    add_p(doc, "EV_3 = OE_3 / 0.10 = 3.18 HKD / 0.10 = 31.80 HKD / Share")
    add_p(doc,
          "Year 3 Expected Intrinsic Equity Value = EV_3 + Net Cash Per Share = 31.80 HKD + (-0.80 HKD) = 31.00 HKD / Share")

    add_h2(doc, "Intrinsic Action Price Matrix")
    add_p(doc, "Action Target Price Formula: Target Price = Year 3 Expected Equity Value / ((1 + Adjusted Hurdle)^3)")
    add_p(doc, "Where Adjusted Hurdle = Base Hurdle + MoS Penalty Premium (8.00%).")

    act_tbl = doc.add_table(rows=6, cols=6)
    act_widths = [1.6, 1.0, 0.9, 1.1, 1.1, 1.2]
    act_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                  WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    headers_act = ["Target Tier / Signal", "Base Hurdle", "MoS Penalty", "Adjusted Hurdle", "Price Target",
                   "Valuation Rationale"]
    for j, h in enumerate(headers_act):
        act_tbl.rows[0].cells[j].paragraphs[0].text = h

    data_act = [
        ["Strong MoS Entry", "30.00%", "8.00%", "38.00%", "11.78 HKD", "30.0% Base IRR + 8.0% Quality MoS Penalty"],
        ["Standard Value Entry", "20.00%", "8.00%", "28.00%", "14.78 HKD", "20.0% Base IRR + 8.0% Quality MoS Penalty"],
        ["Fair Value Threshold", "10.00%", "8.00%", "18.00%", "18.86 HKD", "10.0% Base IRR + 8.0% Quality MoS Penalty"],
        ["Full Valuation Boundary", "4.00%", "8.00%", "12.00%", "22.07 HKD",
         "4.0% Base IRR + 8.0% Quality MoS Penalty"],
        ["Overvalued Boundary", "0.00%", "8.00%", "8.00%", "24.61 HKD", "0.0% Base IRR + 8.0% Quality MoS Penalty"]
    ]

    for i, row_data in enumerate(data_act):
        row_cells = act_tbl.rows[i + 1].cells
        for j, val in enumerate(row_data):
            row_cells[j].paragraphs[0].text = val

    format_table(act_tbl, act_widths, act_aligns)
    add_p(doc, "", space_after=6)

    add_callout_box(
        doc,
        "VALUATION VERDICT & EXECUTION SUMMARY:\n"
        "SMIC's Year-3 Expected Intrinsic Equity Value is calculated at 31.00 HKD per share. Applying our 8.00% Quality Margin "
        "of Safety Penalty (reflecting capital intensity, negative net cash, and yield friction) establishes a Standard Value Entry Target "
        "of 14.78 HKD per share (required hurdle rate of 28.00%). A Strong MoS Entry target is established at 11.78 HKD per share "
        "(required hurdle rate of 38.00%). Investors should utilize these absolute intrinsic thresholds to guide disciplined capital allocation.",
        title="INTRINSIC VALUATION SUMMARY"
    )

    # Save Document
    doc.save(output_filename)
    print(f"Report successfully generated and saved as '{output_filename}'.")


if __name__ == "__main__":
    build_report()