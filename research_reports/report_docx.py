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
# PALETTE & TYPOGRAPHY CONSTANTS
# ==========================================
HEX_PRIMARY = "102C57"  # Deep Navy
HEX_SECONDARY = "35598E"  # Slate Blue
HEX_BODY = "282828"  # Charcoal Body Text
HEX_BG_LIGHT = "F4F6F9"  # Light Grey Shading
HEX_ZEBRA = "F9FAFB"  # Very Light Grey
HEX_BORDER = "D1D5DB"  # Soft Grey
HEX_CALLOUT_BG = "F0F4F8"  # Callout Shading
HEX_WHITE = "FFFFFF"  # Pure White

COLOR_PRIMARY = RGBColor(16, 44, 87)
COLOR_SECONDARY = RGBColor(53, 89, 142)
COLOR_BODY = RGBColor(40, 40, 40)
COLOR_WHITE = RGBColor(255, 255, 255)

FONT_FAMILY = "Arial"


# ==========================================
# XML HELPER FUNCTIONS
# ==========================================
def set_cell_background(cell, hex_color):
    """Sets background shading of a docx table cell."""
    shading_elm = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading_elm)


def set_cell_margins(cell, top=100, bottom=100, left=120, right=120):
    """Sets cell padding in dxa (1 pt = 20 dxa)."""
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('w:top', top), ('w:bottom', bottom), ('w:left', left), ('w:right', right)]:
        node = OxmlElement(m)
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)


def set_cell_border(cell, **kwargs):
    """
    Sets specific borders for a cell.
    kwargs: top, bottom, left, right
    Values: dict(sz=12, val='single', color='102C57', space='0')
    """
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        edge_data = kwargs.get(edge)
        if edge_data:
            border = OxmlElement(f'w:{edge}')
            border.set(qn('w:val'), edge_data.get('val', 'single'))
            border.set(qn('w:sz'), str(edge_data.get('sz', 4)))
            border.set(qn('w:space'), str(edge_data.get('space', 0)))
            border.set(qn('w:color'), edge_data.get('color', 'auto'))
            tcBorders.append(border)
    tcPr.append(tcBorders)


def add_p_border_bottom(paragraph, hex_color=HEX_PRIMARY, sz="12"):
    """Adds a stylish bottom border to a paragraph (used for H1)."""
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), sz)
    bottom.set(qn('w:space'), '4')
    bottom.set(qn('w:color'), hex_color)
    pBdr.append(bottom)
    pPr.append(pBdr)


def apply_table_safety(table):
    """Enforces cantSplit on rows and tblHeader on the first row."""
    for i, row in enumerate(table.rows):
        trPr = row._tr.get_or_add_trPr()
        trPr.append(OxmlElement('w:cantSplit'))
        if i == 0:
            trPr.append(OxmlElement('w:tblHeader'))


# ==========================================
# TYPOGRAPHY & ELEMENT BUILDERS
# ==========================================
def set_font(run, size_pt, bold=False, italic=False, color=COLOR_BODY, name=FONT_FAMILY):
    run.font.name = name
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = color


def add_p(doc, text="", style='Normal', space_after=4, line_spacing=1.15, align=WD_ALIGN_PARAGRAPH.LEFT):
    p = doc.add_paragraph(style=style)
    p.alignment = align
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = line_spacing
    if text:
        run = p.add_run(text)
        set_font(run, 10, bold=False, color=COLOR_BODY)
    return p


def add_title(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.line_spacing = 1.1
    run = p.add_run(text)
    set_font(run, 22, bold=True, color=COLOR_PRIMARY)
    return p


def add_subtitle(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(12)
    run = p.add_run(text)
    set_font(run, 11, bold=True, color=COLOR_SECONDARY)
    return p


def add_h1(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(16)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    set_font(run, 15, bold=True, color=COLOR_PRIMARY)
    add_p_border_bottom(p, hex_color=HEX_PRIMARY, sz="12")
    return p


def add_h2(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    set_font(run, 12.5, bold=True, color=COLOR_SECONDARY)
    return p


def add_h3(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    set_font(run, 10.5, bold=True, color=COLOR_PRIMARY)
    return p


def add_callout_box(doc, text_list, title="EXECUTIVE FORENSIC SUMMARY"):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False

    cell = tbl.cell(0, 0)
    cell.width = Inches(6.9)
    set_cell_background(cell, HEX_CALLOUT_BG)
    set_cell_margins(cell, top=140, bottom=140, left=180, right=180)

    # Set 3pt thick left border only
    border_kwargs = {
        'left': dict(val='single', sz=24, color=HEX_PRIMARY, space=0),
        'top': dict(val='none', sz=0, color='auto', space=0),
        'right': dict(val='none', sz=0, color='auto', space=0),
        'bottom': dict(val='none', sz=0, color='auto', space=0)
    }
    set_cell_border(cell, **border_kwargs)

    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(4)
    run_t = p.add_run(title + "\n")
    set_font(run_t, 10.5, bold=True, color=COLOR_PRIMARY)

    for idx, item in enumerate(text_list):
        p_item = cell.add_paragraph() if idx > 0 else p
        p_item.paragraph_format.space_after = Pt(3)
        p_item.paragraph_format.line_spacing = 1.15
        run = p_item.add_run(item)
        set_font(run, 9.5, bold=False, color=COLOR_BODY)

    doc.add_paragraph().paragraph_format.space_after = Pt(6)


def format_table_headers_and_cells(table, col_widths, col_alignments):
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    apply_table_safety(table)

    for row_idx, row in enumerate(table.rows):
        is_header = (row_idx == 0)
        bg_color = HEX_PRIMARY if is_header else (HEX_ZEBRA if row_idx % 2 == 1 else HEX_WHITE)

        for col_idx, cell in enumerate(row.cells):
            cell.width = Inches(col_widths[col_idx])
            set_cell_background(cell, bg_color)
            set_cell_margins(cell, top=100, bottom=100, left=120, right=120)

            # Subtle grid borders
            border_kwargs = {
                'top': dict(val='single', sz=4, color=HEX_BORDER, space=0),
                'bottom': dict(val='single', sz=4, color=HEX_BORDER, space=0),
                'left': dict(val='single', sz=4, color=HEX_BORDER, space=0),
                'right': dict(val='single', sz=4, color=HEX_BORDER, space=0)
            }
            set_cell_border(cell, **border_kwargs)

            for p in cell.paragraphs:
                p.alignment = col_alignments[col_idx]
                p.paragraph_format.space_after = Pt(0)
                p.paragraph_format.line_spacing = 1.05
                for run in p.runs:
                    if is_header:
                        set_font(run, 9, bold=True, color=COLOR_WHITE)
                    else:
                        set_font(run, 9, bold=False, color=COLOR_BODY)


# ==========================================
# MAIN REPORT BUILDER FUNCTION
# ==========================================
def build_report(output_filename="2338.HK_Equity_Research_Report.docx"):
    doc = Document()

    # 1. Page Margins (0.8 inches all sides)
    sections = doc.sections
    for section in sections:
        section.top_margin = Inches(0.8)
        section.bottom_margin = Inches(0.8)
        section.left_margin = Inches(0.8)
        section.right_margin = Inches(0.8)

    timestamp_str = datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%d %H:%M UTC")

    # Document Header Title
    add_title(doc, "WEICHAI POWER CO., LTD. (2338.HK)")
    add_subtitle(doc, "Comprehensive Fundamental Equity Research, Forensic Credit Audit & Intrinsic Valuation")

    # 2. Header Meta Box (Table)
    meta_table = doc.add_table(rows=2, cols=2)
    meta_widths = [3.45, 3.45]
    meta_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT]

    cell_00 = meta_table.cell(0, 0)
    p00 = cell_00.paragraphs[0]
    r00_1 = p00.add_run("Target Entity: ")
    set_font(r00_1, 9, bold=True, color=COLOR_PRIMARY)
    r00_2 = p00.add_run("Weichai Power Co., Ltd. (2338.HK / 000338.SZ)")
    set_font(r00_2, 9, bold=False, color=COLOR_BODY)

    cell_01 = meta_table.cell(0, 1)
    p01 = cell_01.paragraphs[0]
    r01_1 = p01.add_run("Report Timestamp: ")
    set_font(r01_1, 9, bold=True, color=COLOR_PRIMARY)
    r01_2 = p01.add_run(timestamp_str)
    set_font(r01_2, 9, bold=False, color=COLOR_BODY)

    cell_10 = meta_table.cell(1, 0)
    p10 = cell_10.paragraphs[0]
    r10_1 = p10.add_run("Quality Score / Category: ")
    set_font(r10_1, 9, bold=True, color=COLOR_PRIMARY)
    r10_2 = p10.add_run("75.0% / GOOD Asset (Score: 15/20)")
    set_font(r10_2, 9, bold=False, color=COLOR_BODY)

    cell_11 = meta_table.cell(1, 1)
    p11 = cell_11.paragraphs[0]
    r11_1 = p11.add_run("Primary Moat Vector: ")
    set_font(r11_1, 9, bold=True, color=COLOR_PRIMARY)
    r11_2 = p11.add_run("Low-Cost Scale & Integrated Powertrain Ecosystem")
    set_font(r11_2, 9, bold=False, color=COLOR_BODY)

    for row in meta_table.rows:
        for c_idx, cell in enumerate(row.cells):
            cell.width = Inches(meta_widths[c_idx])
            set_cell_background(cell, HEX_BG_LIGHT)
            set_cell_margins(cell, top=80, bottom=80, left=100, right=100)
            set_cell_border(cell, top=dict(val='single', sz=4, color=HEX_BORDER),
                            bottom=dict(val='single', sz=4, color=HEX_BORDER),
                            left=dict(val='single', sz=4, color=HEX_BORDER),
                            right=dict(val='single', sz=4, color=HEX_BORDER))

    doc.add_paragraph().paragraph_format.space_after = Pt(6)

    # Executive Callout
    callout_text = [
        "1. Strategic Dominance in Heavy Powertrains: Weichai Power commands an absolute lead in China's commercial vehicle heavy-duty truck (HDT) engine market (>30%-35% market share) and a near-monopoly in natural gas (LNG) truck engines (>60% domestic share), anchored by its proprietary 'Golden Powertrain' integration (Weichai Engine + Fast Gearbox + Hande Axle).",
        "2. Pristine Balance Sheet Fortitude: The enterprise operates in a strong net cash position of RMB 35.76B (FY2025), generating annual Operating Cash Flow of RMB 26B-28B that clears all interest-bearing financial liabilities (inclusive of IFRS 16 lease obligations) in just 1.15 years.",
        "3. High-Velocity Cash Conversion: Multi-year forensic analysis confirms superior earnings quality, boasting a 3-year average Owner's Earnings conversion ratio of 129.32% relative to reported net income, driven by D&A charges consistently exceeding maintenance CapEx needs.",
        "4. Intrinsic Valuation & Margin of Safety: Based on a 3-year baseline Owner's Earnings model (OE_0 = RMB 6,963.90M, 5.5% g), the intrinsic fair entry threshold sits at HKD 8.16 per share (Standard Entry Target at 25.0% MoS-adjusted required hurdle), establishing a clear reference for disciplined capital allocation."
    ]
    add_callout_box(doc, callout_text)

    # ==========================================
    # MODULE 1: BUSINESS MODEL & OPERATIONAL ARCHITECTURE
    # ==========================================
    add_h1(doc, "1. Business Model & Operational Value Architecture")

    p = add_p(doc)
    r = p.add_run(
        "Weichai Power Co., Ltd. (2338.HK) operates as a vertically integrated industrial engineering conglomerate specializing in commercial vehicle powertrains, heavy truck manufacturing, intelligent intralogistics, and high-displacement power generation. The business functions as a dynamic economic system transforming raw metallurgy, specialized castings, and microelectronics into high-durability mechanical systems and automated warehouse solutions.")

    add_h2(doc, "Core Product & Proprietary Service Lineup")

    p = add_p(doc)
    p.add_run("• Powertrain Systems & ICE/NG Engines: ").bold = True
    p.add_run(
        "High-speed and large-bore diesel and natural gas engines spanning 2.3L to 15.33L displacements (WP and Baudouin series). The lineup powers heavy-duty commercial trucks, construction equipment, agricultural machinery, marine vessels, and data center backup power generators.\n")
    p.add_run("• Heavy-Duty Commercial Vehicles: ").bold = True
    p.add_run(
        "Complete heavy truck chassis, specialized vehicles, and tractors manufactured under the Shaanxi Heavy Duty Automobile subsidiary ecosystem.\n")
    p.add_run("• Drivetrain & Components: ").bold = True
    p.add_run(
        "Heavy-duty mechanical transmissions (Fast Gear), specialized drive axles (Hande Axle), hydraulic systems (Linde Hydraulics), and electronic control units (ECU).\n")
    p.add_run("• Smart Logistics & Warehouse Automation: ").bold = True
    p.add_run(
        "Supply chain automation, automated guided vehicles (AGVs), software platforms, and industrial forklift trucks managed through majority-owned KION Group AG (including Linde Material Handling and Dematic).\n")
    p.add_run("• New Energy & Alternative Powertrains: ").bold = True
    p.add_run(
        "Pure electric drive axles, high-pressure common-rail natural gas powertrains (WP13NG/WP15NG), and commercial hydrogen fuel cell stacks.")

    add_h2(doc, "Revenue Mix & Strategic Segment Concentration")

    # Table 1: Revenue Mix
    t1 = doc.add_table(rows=5, cols=4)
    t1_widths = [2.2, 1.2, 1.3, 2.2]
    t1_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    headers_t1 = ["Operating Segment", "% of Total Revenue", "Strategic Margin Profile",
                  "Core Economic Role / Value Driver"]
    for idx, h in enumerate(headers_t1):
        t1.cell(0, idx).paragraphs[0].text = h

    data_t1 = [
        ["Smart Logistics (KION Group AG)", "39.3%", "Moderate (10%-12% EBITDA)",
         "Global counter-cyclical cash flow & automation growth"],
        ["Commercial Vehicles & Components", "29.8%", "Volume Base (4%-6% Net)",
         "Vehicle integration & Golden Powertrain pull-through"],
        ["Engine Segment (External & Internal)", "22.8%", "High Margin (15%-22% EBIT)",
         "Core technological control point & pricing power engine"],
        ["Agricultural & Other Equipment", "8.1%", "Stable (8%-10% Operating)",
         "Synergistic off-highway engine utilization expansion"]
    ]

    for r_idx, row_data in enumerate(data_t1):
        for c_idx, val in enumerate(row_data):
            t1.cell(r_idx + 1, c_idx).paragraphs[0].text = val

    format_table_headers_and_cells(t1, t1_widths, t1_aligns)
    doc.add_paragraph().paragraph_format.space_after = Pt(4)

    add_h2(doc, "Economic Utility & Pain Points Solved")
    p = add_p(doc)
    p.add_run("Weichai solves three critical economic bottlenecks for its B2B customers:\n")
    p.add_run(
        "1. High Freight Total Cost of Ownership (TCO): Fuel costs represent 30%-40% of fleet operating expenses. Weichai's commercialized diesel engines achieve >53% brake thermal efficiency (BTE), cutting fuel consumption by 5%-8% relative to peer averages.\n")
    p.add_run(
        "2. Mission-Critical Grid Backstop for AIDC: AI data centers and industrial infrastructure require high-density, instant-start backup power generation. Weichai's large-bore engines provide high power density and reliable emergency start capabilities.\n")
    p.add_run(
        "3. Tightening Regulatory Emission Mandates: Commercial fleets facing strict China VIb and Euro VII emission standards rely on Weichai's integrated post-treatment systems and high-efficiency natural gas platforms.")

    # ==========================================
    # MODULE 2: INDUSTRY ARCHITECTURE & VALUE CHAIN
    # ==========================================
    add_h1(doc, "2. Industry Architecture & Competitive Value Chain")

    p = add_p(doc)
    p.add_run(
        "The commercial vehicle powertrain and intralogistics industries are characterized by high capital intensity, strict emissions compliance barriers, and significant design-in switching costs. The global powertrain market expands at a steady 3.5%-4.5% CAGR, while high-bore data center backup power and warehouse automation grow at faster 8%-11% trajectories.")

    add_h2(doc, "Value Chain Profit Pool Mapping: Valleys vs. Mountains")

    # Table 2: Profit Pool Mapping
    t2 = doc.add_table(rows=4, cols=4)
    t2_widths = [1.8, 1.3, 1.4, 2.4]
    t2_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    headers_t2 = ["Value Chain Node", "Profit Pool Classification", "Operating Margin Range",
                  "Value Capture Mechanism & Barriers"]
    for idx, h in enumerate(headers_t2):
        t2.cell(0, idx).paragraphs[0].text = h

    data_t2 = [
        ["Standard Truck Chassis Assembly", "The Valley (Commoditized)", "3.0% - 5.0% Net",
         "Low differentiation, intense domestic price competition"],
        ["High-Efficiency ICE & LNG Engines", "The Mountain (Control Point)", "15.0% - 22.0% EBIT",
         "Thermal efficiency IP, ECU software calibration, design-in lock"],
        ["Large-Bore AIDC Backup Generators", "The Mountain (Control Point)", "20.0% - 25.0% EBIT",
         "Custom power density, rigorous reliability certifications"]
    ]

    for r_idx, row_data in enumerate(data_t2):
        for c_idx, val in enumerate(row_data):
            t2.cell(r_idx + 1, c_idx).paragraphs[0].text = val

    format_table_headers_and_cells(t2, t2_widths, t2_aligns)
    doc.add_paragraph().paragraph_format.space_after = Pt(4)

    add_h2(doc, "Market Share Distribution & Competitive Matrix")

    # Table 3: Market Share
    t3 = doc.add_table(rows=5, cols=4)
    t3_widths = [1.8, 1.5, 1.5, 2.1]
    t3_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    headers_t3 = ["Competitor / Player", "China Heavy Engine Share", "China LNG Engine Share",
                  "Key Strategic Advantage / Positioning"]
    for idx, h in enumerate(headers_t3):
        t3.cell(0, idx).paragraphs[0].text = h

    data_t3 = [
        ["Weichai Power (2338.HK)", "30.0% - 35.0% (Rank 1)", ">60.0% (Dominant)",
         "Golden Powertrain ecosystem, lowest unit cost, >53% BTE"],
        ["Yuchai Machinery Group", "10.0% - 12.0% (Rank 2)", "12.0% - 15.0%",
         "Strong in medium-duty and bus engines, weaker in LNG"],
        ["FAW Jiefang Power", "12.0% - 15.0% (Captive)", "<10.0%",
         "In-house supply for FAW trucks, limited external sales"],
        ["Cummins JVs (DCEC / Foton)", "12.0% - 14.0% (Combined)", "10.0% - 12.0%",
         "Global technology standard, premium fleet brand equity"]
    ]

    for r_idx, row_data in enumerate(data_t3):
        for c_idx, val in enumerate(row_data):
            t3.cell(r_idx + 1, c_idx).paragraphs[0].text = val

    format_table_headers_and_cells(t3, t3_widths, t3_aligns)
    doc.add_paragraph().paragraph_format.space_after = Pt(4)

    # ==========================================
    # MODULE 3: CORPORATE BIOGRAPHY & GOVERNANCE
    # ==========================================
    add_h1(doc, "3. Corporate Biography, Governance Architecture & Alignment")

    add_h2(doc, "Chronological Narrative Biography")
    p = add_p(doc)
    p.add_run(
        "Weichai Power traces its origin to 1946 with the founding of Weifang Diesel Engine Works in Shandong. Reengineered into a joint-stock company in 2002, Weichai listed on the Hong Kong Stock Exchange (2338.HK) in 2004 to build modern production infrastructure. In 2005, management executed a pivotal vertical integration by acquiring Torch Automobile Group, gaining control of Shaanxi Heavy Duty Automobile and Fast Gear. This created China's first integrated commercial vehicle powertrain loop—the 'Golden Powertrain'. In 2012, Weichai expanded globally by acquiring a controlling stake in German intralogistics leader KION Group AG for over €700M. Following the retirement of long-time Chairman Tan Xuguang in August 2024, executive leadership transitioned seamlessly to Chairman Ma Changhai and CEO Wang Decheng.")

    add_h2(doc, "Governance, Shareholding Structure & Alignment Table")

    # Table 4: Governance
    t4 = doc.add_table(rows=4, cols=4)
    t4_widths = [2.0, 1.8, 1.4, 1.7]
    t4_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    headers_t4 = ["Shareholder / Executive Entity", "Holding Type / Title", "Equity Stake % / Shares",
                  "Governance Alignment & Mandate"]
    for idx, h in enumerate(headers_t4):
        t4.cell(0, idx).paragraphs[0].text = h

    data_t4 = [
        ["Weichai Holding Group Co., Ltd.", "Direct Controlling Shareholder", "16.3% - 17.5% (A-Shares)",
         "State-owned holding vehicle under Shandong SASAC"],
        ["HKSCC Nominees Limited", "Public Institutional H-Shares", "22.1% (H-Shares)",
         "Global institutional float on HKEX"],
        ["Shandong Heavy Industry Group (SHIG)", "Ultimate Beneficial Owner (UBO)", "100% Control of Parent",
         "Provincial SASAC governance & strategic capital oversight"]
    ]

    for r_idx, row_data in enumerate(data_t4):
        for c_idx, val in enumerate(row_data):
            t4.cell(r_idx + 1, c_idx).paragraphs[0].text = val

    format_table_headers_and_cells(t4, t4_widths, t4_aligns)
    doc.add_paragraph().paragraph_format.space_after = Pt(4)

    # ==========================================
    # MODULE 4: BALANCE SHEET FORTITUDE & LEVERAGE
    # ==========================================
    add_h1(doc, "4. Balance Sheet Fortitude & Financial Leverage Audit")

    p = add_p(doc)
    p.add_run("Comprehensive Debt Audit Rule: ").bold = True
    p.add_run(
        "To eliminate leverage understatement, Total Comprehensive Financial Debt is strictly defined as Short-Term Debt + Long-Term Debt + Capitalized Lease Liabilities (IFRS 16 / ASC 842).\n")
    p.add_run("Total Debt = Short-Term Debt + Long-Term Debt + Capitalized Lease Liabilities")

    add_h2(doc, "The Comprehensive Financial Leverage Ledger")

    # Table 5: Solvency Ledger
    t5 = doc.add_table(rows=8, cols=5)
    t5_widths = [2.5, 1.1, 1.1, 1.1, 1.1]
    t5_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                 WD_ALIGN_PARAGRAPH.RIGHT]

    headers_t5 = ["Core Solvency Metric (RMB Million)", "FY2023", "FY2024", "FY2025", "3-Year Trend"]
    for idx, h in enumerate(headers_t5):
        t5.cell(0, idx).paragraphs[0].text = h

    data_t5 = [
        ["Short-Term Debt & Current Portion", "16,784.13", "22,772.44", "9,354.64", "Deleveraged"],
        ["Long-Term Debt (Bonds/Notes/Loans)", "26,910.02", "15,633.13", "18,247.95", "Reduced"],
        ["Capitalized Lease Liabilities (IFRS 16)", "4,336.71", "4,831.60", "5,346.22", "Controlled"],
        ["Total Comprehensive Financial Debt", "48,030.86", "43,237.17", "32,948.81", "-31.4% Total Reduction"],
        ["(-) Cash & Short-Term Investments", "92,856.87", "72,066.93", "68,712.66", "Strong Cash Buffer"],
        ["Net Financial Debt (Cash)", "(44,826.01)", "(28,829.76)", "(35,763.85)", "Fortress Net Cash"],
        ["Total Shareholder Equity", "112,685.73", "121,958.66", "131,062.02", "Expanding Book Value"]
    ]

    for r_idx, row_data in enumerate(data_t5):
        for c_idx, val in enumerate(row_data):
            t5.cell(r_idx + 1, c_idx).paragraphs[0].text = val

    format_table_headers_and_cells(t5, t5_widths, t5_aligns)
    doc.add_paragraph().paragraph_format.space_after = Pt(4)

    add_h2(doc, "Solvency Targets & Credit Horizon")

    # Table 6: Solvency Targets
    t6 = doc.add_table(rows=4, cols=5)
    t6_widths = [2.5, 1.1, 1.1, 1.1, 1.1]
    t6_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                 WD_ALIGN_PARAGRAPH.CENTER]

    headers_t6 = ["Leverage & Solvency Ratio", "FY2023", "FY2024", "FY2025", "Risk Threshold Audit"]
    for idx, h in enumerate(headers_t6):
        t6.cell(0, idx).paragraphs[0].text = h

    data_t6 = [
        ["Total Debt / Equity (D/E)", "0.426x", "0.355x", "0.251x", "Pristine Deleveraging"],
        ["Operating Cash Flow Baseline (RMB M)", "27,531.85", "26,094.00", "28,680.00", "Highly Consistent"],
        ["Debt Clearance Horizon (Total Debt / OCF)", "1.74 Years", "1.66 Years", "1.15 Years",
         "PRISTINE (< 4.0x Flag)"]
    ]

    for r_idx, row_data in enumerate(data_t6):
        for c_idx, val in enumerate(row_data):
            t6.cell(r_idx + 1, c_idx).paragraphs[0].text = val

    format_table_headers_and_cells(t6, t6_widths, t6_aligns)
    doc.add_paragraph().paragraph_format.space_after = Pt(4)

    add_h2(doc, "3-Step DuPont Decomposition Vector")

    # Table 7: DuPont
    t7 = doc.add_table(rows=5, cols=5)
    t7_widths = [2.5, 1.1, 1.1, 1.1, 1.1]
    t7_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                 WD_ALIGN_PARAGRAPH.LEFT]

    headers_t7 = ["DuPont Layer", "FY2023", "FY2024", "FY2025", "Structural Analysis"]
    for idx, h in enumerate(headers_t7):
        t7.cell(0, idx).paragraphs[0].text = h

    data_t7 = [
        ["(1) Net Profit Margin (%)", "5.24%", "6.62%", "6.32%", "Margin expansion via LNG/AIDC engines"],
        ["(2) Asset Turnover Ratio (x)", "0.640x", "0.627x", "0.631x", "Stable global asset velocity"],
        ["(3) Equity Multiplier (x)", "2.966x", "2.819x", "2.804x", "Contracting leverage layer"],
        ["(=) Return on Equity (ROE %)", "9.95%", "11.70%", "11.18%", "Quality margin-driven ROE"]
    ]

    for r_idx, row_data in enumerate(data_t7):
        for c_idx, val in enumerate(row_data):
            t7.cell(r_idx + 1, c_idx).paragraphs[0].text = val

    format_table_headers_and_cells(t7, t7_widths, t7_aligns)
    doc.add_paragraph().paragraph_format.space_after = Pt(4)

    add_h2(doc, "Asset Substance & Impairment Testing")
    p = add_p(doc)
    p.add_run("• Goodwill & Intangible Concentration: ").bold = True
    p.add_run(
        "Goodwill (RMB 25,268.78M) + Net Intangibles (RMB 22,338.18M) = RMB 47,606.96M, representing 12.96% of Total Assets (RMB 367,475.60M).\n")
    p.add_run("• Tangible Book Value Equity Core: ").bold = True
    p.add_run(
        "RMB 131,062.02M Total Equity minus RMB 47,606.96M Intangibles = RMB 83,455.06M in hard tangible equity value.")

    # ==========================================
    # MODULE 5: EARNINGS QUALITY & CASH FLOW
    # ==========================================
    add_h1(doc, "5. Earnings Quality & Cash Flow Physics Audit")

    p = add_p(doc)
    p.add_run("Owner's Earnings Formula: ").bold = True
    p.add_run("OE = Attributable NOPLAT + Non-Cash D&A - Maintenance CapEx - Working Capital Investment (WCInv)")

    add_h2(doc, "Revenue-to-Cash Conversion Ledger")

    # Table 8: Cash Conversion
    t8 = doc.add_table(rows=6, cols=5)
    t8_widths = [2.5, 1.1, 1.1, 1.1, 1.1]
    t8_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                 WD_ALIGN_PARAGRAPH.RIGHT]

    headers_t8 = ["Cash Generation Metric (RMB M)", "FY2023", "FY2024", "FY2025", "3-Year Average / Trend"]
    for idx, h in enumerate(headers_t8):
        t8.cell(0, idx).paragraphs[0].text = h

    data_t8 = [
        ["Net Income (Consolidated)", "11,211.61", "14,277.68", "13,680.32", "13,056.54 Avg"],
        ["(+) Non-Cash D&A", "11,909.00", "12,668.00", "13,438.00", "12,671.67 Avg"],
        ["(-) Estimated Maintenance CapEx", "8,336.30", "8,867.60", "9,406.60", "70.0% of D&A Proxy"],
        ["(=) Owner's Earnings (OE)", "14,784.31", "18,078.08", "17,711.72", "16,858.04 Avg"],
        ["OE Conversion Ratio (OE / Net Income)", "131.87%", "126.62%", "129.47%", "129.32% Avg (Pristine)"]
    ]

    for r_idx, row_data in enumerate(data_t8):
        for c_idx, val in enumerate(row_data):
            t8.cell(r_idx + 1, c_idx).paragraphs[0].text = val

    format_table_headers_and_cells(t8, t8_widths, t8_aligns)
    doc.add_paragraph().paragraph_format.space_after = Pt(4)

    add_h2(doc, "Capital Intensity & Operational Velocity Matrix")

    # Table 9: Velocity Matrix
    t9 = doc.add_table(rows=4, cols=5)
    t9_widths = [2.5, 1.1, 1.1, 1.1, 1.1]
    t9_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                 WD_ALIGN_PARAGRAPH.LEFT]

    headers_t9 = ["Efficiency Metric", "FY2023", "FY2024", "FY2025", "Core Diagnostic Analysis"]
    for idx, h in enumerate(headers_t9):
        t9.cell(0, idx).paragraphs[0].text = h

    data_t9 = [
        ["Gross Profit Margin (%)", "19.90%", "21.90%", "21.00%", "5Y GPM Standard Dev (σ) = 1.64% (Stable)"],
        ["Capital Intensity Ratio (CapEx / OCF)", "43.26%", "47.59%", "45.81%", "3Y Avg = 45.55% (Capital Efficient)"],
        ["Cash Conversion Cycle (CCC Days)", "31.82 Days", "33.74 Days", "32.10 Days",
         "DIO: 71.4 + DSO: 42.1 - DPO: 81.4"]
    ]

    for r_idx, row_data in enumerate(data_t9):
        for c_idx, val in enumerate(row_data):
            t9.cell(r_idx + 1, c_idx).paragraphs[0].text = val

    format_table_headers_and_cells(t9, t9_widths, t9_aligns)
    doc.add_paragraph().paragraph_format.space_after = Pt(4)

    # ==========================================
    # MODULE 6: STRATEGIC FRANCHISE MOAT & LONGEVITY
    # ==========================================
    add_h1(doc, "6. Strategic Franchise Moat & Longevity Judgment")

    add_h2(doc, "Structural Defense Matrix (1-5 Scoring)")

    # Table 10: Moat Matrix
    t10 = doc.add_table(rows=5, cols=3)
    t10_widths = [2.2, 0.8, 3.9]
    t10_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT]

    headers_t10 = ["Strategic Moat Pillar", "Score", "Strategic Evidence Evaluation & Empirical Justification"]
    for idx, h in enumerate(headers_t10):
        t10.cell(0, idx).paragraphs[0].text = h

    data_t10 = [
        ["Customer Lock-In & Switching Cost", "4 / 5",
         "Deep multi-year design-in integration with truck OEMs; 24-36 month chassis re-platforming barriers."],
        ["Unit Economic Scale Protections", "4 / 5",
         "Absolute scale leader in Weifang foundry production; low-cost Golden Powertrain loop protects margins."],
        ["CAP Longevity (Competitive Period)", "3 / 5",
         "Robust 5-10Y perimeter in long-haul LNG/diesel and AIDC power; gradual erosion risk in short-haul BEVs."],
        ["Antifragile Structural Resilience", "4 / 5",
         "Dual hedge: Natural gas demand surges when diesel troughs; KION logistics provides overseas cash flow."]
    ]

    for r_idx, row_data in enumerate(data_t10):
        for c_idx, val in enumerate(row_data):
            t10.cell(r_idx + 1, c_idx).paragraphs[0].text = val

    format_table_headers_and_cells(t10, t10_widths, t10_aligns)
    doc.add_paragraph().paragraph_format.space_after = Pt(4)

    add_h2(doc, "Quality Score & Asset Categorization Summary")
    p = add_p(doc)
    p.add_run("• Total Pillar Score: ").bold = True
    p.add_run("15 / 20\n")
    p.add_run("• Quality Score Calculation: ").bold = True
    p.add_run("(15 / 20) * 100% = 75.0%\n")
    p.add_run("• Asset Categorization: ").bold = True
    p.add_run("GOOD Asset (Threshold: 60.0% <= Score < 80.0%)\n")
    p.add_run("• Primary Moat Vector: ").bold = True
    p.add_run("Low-Cost Scale Leadership & Integrated Powertrain Ecosystem Lock-In.\n")
    p.add_run("• Pricing Power Proof: ").bold = True
    p.add_run(
        "Low 5-year Gross Profit Margin standard deviation (σ = 1.64%) proves an ability to pass through raw material cost inflation (steel, iron, palladium) to OEMs and fleet buyers.")

    add_h2(doc, "The 10-Year Terminal Failure Vector ('The Kill Shot')")
    p = add_p(doc)
    p.add_run("Existential Degradation Catalyst (Score: 3/5 Vulnerability): ").bold = True
    p.add_run(
        "Rapid Cost Parity and Energy Density Breakthroughs in Heavy-Duty Commercial Vehicle Electrification (BEV/Solid-State Batteries). If battery energy density doubles while pack costs fall significantly, battery-electric heavy trucks will become TCO-accretive for long-haul routes (>800 km). This would bypass internal combustion engines and mechanical transmissions entirely, disintermediating Weichai's 'Golden Powertrain' value capture node.")

    add_h2(doc, "Business Quality Verdict")
    p = add_p(doc)
    p.add_run(
        "Weichai Power represents a high-quality industrial compounder operating an efficient cash conversion machine, supported by an average Owner's Earnings conversion ratio of 129.32% and a net cash balance sheet of RMB 35.76B. Its strategic moat is well-defended in heavy-duty natural gas transport and large-bore data center power generation over a 5-to-10-year horizon. While long-term commercial vehicle powertrain electrification presents a secular substitution vector, Weichai's strong balance sheet and intralogistics diversification ensure high structural resilience.")

    # ==========================================
    # MODULE 7: INTRINSIC VALUATION & ACTION MATRIX
    # ==========================================
    add_h1(doc, "7. Intrinsic Valuation & Action Price Matrix")

    add_h2(doc, "Quality-to-Penalty Translation Audit")
    p = add_p(doc)
    p.add_run("• Max MoS Penalty Cap: ").bold = True
    p.add_run("20.0%\n")
    p.add_run("• MoS Penalty Premium Formula: ").bold = True
    p.add_run("MoS_Penalty_Premium = (1 - Quality_Score) * 20.0%\n")
    p.add_run("• Calculated MoS Penalty: ").bold = True
    p.add_run("(1 - 0.7500) * 20.0% = +5.00% Required Hurdle Premium")

    add_h2(doc, "First-Principles Valuation Inputs Table")

    # Table 11: Inputs
    t11 = doc.add_table(rows=7, cols=3)
    t11_widths = [2.5, 1.5, 2.9]
    t11_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    headers_t11 = ["Valuation Input Parameter", "Input Value", "Analytical Source & Methodology"]
    for idx, h in enumerate(headers_t11):
        t11.cell(0, idx).paragraphs[0].text = h

    data_t11 = [
        ["Baseline Owner's Earnings (OE_0)", "RMB 6,963.90 Million",
         "FY2025 Owner's Earnings (NOPLAT + D&A - Maint CapEx - WCInv)"],
        ["FX Rate (Reporting to Market)", "1.1622 HKD / CNY", "Spot conversion rate (1 CNY = 1.1622 HKD)"],
        ["Total Shares Outstanding", "8,570.73 Million", "Consolidated diluted share count"],
        ["Normalized OE_0 per share", "HKD 0.9443 / share", "Baseline OE_0 converted to HKD per share"],
        ["Net Cash Per Share Floor", "HKD 4.840 / share", "Net Cash RMB 35,763.85M converted to HKD divided by shares"],
        ["Sustainable OE Growth Rate (g)", "5.50% Annualized",
         "Baseline compounding rate across commercial & power gen units"]
    ]

    for r_idx, row_data in enumerate(data_t11):
        for c_idx, val in enumerate(row_data):
            t11.cell(r_idx + 1, c_idx).paragraphs[0].text = val

    format_table_headers_and_cells(t11, t11_widths, t11_aligns)
    doc.add_paragraph().paragraph_format.space_after = Pt(4)

    add_h2(doc, "First-Principles Value Bridge Equations")
    p = add_p(doc)
    p.add_run("1. Year-3 Compounded OE per share (OE_3):\n").bold = True
    p.add_run("   OE_3 = OE_0 * (1 + g)^3 = 0.9443 * (1 + 0.055)^3 = HKD 1.1088 per share\n\n")
    p.add_run("2. Terminal Valuation (EV_3) at 10.0% Yield Hurdle (10x Exit Multiple):\n").bold = True
    p.add_run("   EV_3 = OE_3 / 0.1000 = 1.1088 / 0.1000 = HKD 11.088 per share\n\n")
    p.add_run("3. Year-3 Expected Intrinsic Equity Value (Equity Value_3):\n").bold = True
    p.add_run("   Equity Value_3 = EV_3 + Net Cash Per Share = 11.088 + 4.840 = HKD 15.928 per share\n\n")
    p.add_run("4. Action Price Target Formula:\n").bold = True
    p.add_run("   Adjusted Hurdle = Base Hurdle + MoS Penalty Premium (5.00%)\n")
    p.add_run("   Action Price Target = Equity Value_3 / ((1 + Adjusted Hurdle)^3)")

    add_h2(doc, "Intrinsic Action Price Matrix Table")

    # Table 12: Action Matrix
    t12 = doc.add_table(rows=6, cols=6)
    t12_widths = [1.5, 0.9, 0.9, 1.0, 1.1, 1.5]
    t12_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                  WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    headers_t12 = ["Target Tier / Signal", "Base Hurdle", "MoS Penalty", "Adjusted Hurdle", "Intrinsic Entry Price",
                   "Valuation Rationale / Threshold"]
    for idx, h in enumerate(headers_t12):
        t12.cell(0, idx).paragraphs[0].text = h

    data_t12 = [
        ["Strong MoS Entry", "30.0%", "+5.00%", "35.0%", "HKD 6.47",
         "Deep value accumulation entry offering maximum return margin"],
        ["Standard Value Entry", "20.0%", "+5.00%", "25.0%", "HKD 8.16",
         "Fair buy-side entry threshold for 20% net base return"],
        ["Fair Value Threshold", "10.0%", "+5.00%", "15.0%", "HKD 10.47",
         "Intrinsic cost basis floor matching terminal yield"],
        ["Full Valuation / Exit", "4.0%", "+5.00%", "9.0%", "HKD 12.30",
         "Upper boundary of intrinsic fair value; consider trimming"],
        ["Overvalued Boundary", "0.0%", "+5.00%", "5.0%", "HKD 13.76",
         "Absolute ceiling; zero base hurdle entry threshold"]
    ]

    for r_idx, row_data in enumerate(data_t12):
        for c_idx, val in enumerate(row_data):
            t12.cell(r_idx + 1, c_idx).paragraphs[0].text = val

    format_table_headers_and_cells(t12, t12_widths, t12_aligns)
    doc.add_paragraph().paragraph_format.space_after = Pt(8)

    # Save Document
    doc.save(output_filename)
    print(f"Report successfully generated: {output_filename}")


if __name__ == "__main__":
    build_report()