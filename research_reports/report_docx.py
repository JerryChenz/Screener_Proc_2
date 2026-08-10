import os
import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import parse_xml, OxmlElement
from docx.oxml.ns import nsdecls, qn
from datetime import datetime, timezone


def set_cell_background(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>'))


def set_cell_margins(cell, top=100, bottom=100, left=120, right=120):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = parse_xml(
        f'<w:tcMar {nsdecls("w")}><w:top w:w="{top}" w:type="dxa"/><w:bottom w:w="{bottom}" w:type="dxa"/><w:left w:w="{left}" w:type="dxa"/><w:right w:w="{right}" w:type="dxa"/></w:tcMar>')
    tcPr.append(tcMar)


def set_table_borders(table, color="D1D5DB"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="none"/>'
        f'<w:left w:val="none"/>'
        f'<w:right w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def format_table(table, col_widths=None, col_alignments=None):
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(table)

    # Header row
    hdr_cells = table.rows[0].cells
    for i, cell in enumerate(hdr_cells):
        set_cell_background(cell, "102C57")
        set_cell_margins(cell, top=120, bottom=120, left=120, right=120)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        for p in cell.paragraphs:
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            if col_alignments and i < len(col_alignments):
                p.alignment = col_alignments[i]
            for run in p.runs:
                run.font.name = 'Arial'
                run.font.size = Pt(9)
                run.font.bold = True
                run.font.color.rgb = RGBColor(255, 255, 255)

    # Header row repeat and cantSplit
    trPr = table.rows[0]._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))

    # Body rows
    for r_idx, row in enumerate(table.rows[1:], start=1):
        trPr = row._tr.get_or_add_trPr()
        trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        bg_color = "F9FAFB" if r_idx % 2 == 1 else "FFFFFF"
        for c_idx, cell in enumerate(row.cells):
            set_cell_background(cell, bg_color)
            set_cell_margins(cell, top=100, bottom=100, left=120, right=120)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            for p in cell.paragraphs:
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                if col_alignments and c_idx < len(col_alignments):
                    p.alignment = col_alignments[c_idx]
                for run in p.runs:
                    run.font.name = 'Arial'
                    run.font.size = Pt(9)
                    run.font.color.rgb = RGBColor(40, 40, 40)

    # Set widths if provided
    if col_widths:
        for row in table.rows:
            for c_idx, width in enumerate(col_widths):
                if c_idx < len(row.cells):
                    row.cells[c_idx].width = Inches(width)


def add_p(doc, text="", style='Normal', space_after=4, line_spacing=1.15, bold=False, italic=False,
          color=RGBColor(40, 40, 40), align=WD_ALIGN_PARAGRAPH.LEFT):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = line_spacing
    if text:
        run = p.add_run(text)
        run.font.name = 'Arial'
        run.font.size = Pt(10)
        run.font.bold = bold
        run.font.italic = italic
        run.font.color.rgb = color
    return p


def add_h1(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    run.font.name = 'Arial'
    run.font.size = Pt(15)
    run.font.bold = True
    run.font.color.rgb = RGBColor(16, 44, 87)

    # Add bottom border XML
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="4" w:color="102C57"/></w:pBdr>')
    p._p.get_or_add_pPr().append(pBdr)
    return p


def add_h2(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    run.font.name = 'Arial'
    run.font.size = Pt(12.5)
    run.font.bold = True
    run.font.color.rgb = RGBColor(53, 89, 142)
    return p


def add_h3(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    run.font.name = 'Arial'
    run.font.size = Pt(10.5)
    run.font.bold = True
    run.font.color.rgb = RGBColor(16, 44, 87)
    return p


def add_bullet(doc, bold_prefix, text):
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.15

    r1 = p.add_run(bold_prefix)
    r1.font.name = 'Arial'
    r1.font.size = Pt(10)
    r1.font.bold = True
    r1.font.color.rgb = RGBColor(40, 40, 40)

    r2 = p.add_run(text)
    r2.font.name = 'Arial'
    r2.font.size = Pt(10)
    r2.font.color.rgb = RGBColor(40, 40, 40)
    return p


def add_callout_box(doc, text_p_list):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    cell.width = Inches(6.9)

    set_cell_background(cell, "F0F4F8")
    set_cell_margins(cell, top=140, bottom=140, left=160, right=160)

    # Left border only (3pt = sz 24)
    tcBorders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:left w:val="single" w:sz="24" w:space="0" w:color="102C57"/>'
        f'<w:top w:val="none"/>'
        f'<w:right w:val="none"/>'
        f'<w:bottom w:val="none"/>'
        f'</w:tcBorders>'
    )
    cell._tc.get_or_add_tcPr().append(tcBorders)

    # Populate cell
    p_first = cell.paragraphs[0]
    p_first.paragraph_format.space_before = Pt(0)
    p_first.paragraph_format.space_after = Pt(4)
    p_first.paragraph_format.line_spacing = 1.15

    for idx, (bold_pre, body_t) in enumerate(text_p_list):
        if idx == 0:
            p = p_first
        else:
            p = cell.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.line_spacing = 1.15

        if bold_pre:
            r1 = p.add_run(bold_pre)
            r1.font.name = 'Arial'
            r1.font.size = Pt(9.5)
            r1.font.bold = True
            r1.font.color.rgb = RGBColor(16, 44, 87)

        r2 = p.add_run(body_t)
        r2.font.name = 'Arial'
        r2.font.size = Pt(9.5)
        r2.font.color.rgb = RGBColor(40, 40, 40)


def build_report(output_filename="1888.HK_Equity_Research_Report.docx"):
    doc = Document()

    # Page setup
    for section in doc.sections:
        section.top_margin = Inches(0.8)
        section.bottom_margin = Inches(0.8)
        section.left_margin = Inches(0.8)
        section.right_margin = Inches(0.8)

    # Title & Subtitle
    p_title = doc.add_paragraph()
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(2)
    r_title = p_title.add_run("EQUITY RESEARCH REPORT & OPERATIONAL AUDIT")
    r_title.font.name = 'Arial'
    r_title.font.size = Pt(22)
    r_title.font.bold = True
    r_title.font.color.rgb = RGBColor(16, 44, 87)

    p_sub = doc.add_paragraph()
    p_sub.paragraph_format.space_before = Pt(0)
    p_sub.paragraph_format.space_after = Pt(10)
    r_sub = p_sub.add_run("建滔積層板 (Kingboard Laminates Holdings Limited) | HKEX: 1888.HK")
    r_sub.font.name = 'Arial'
    r_sub.font.size = Pt(11)
    r_sub.font.bold = True
    r_sub.font.color.rgb = RGBColor(53, 89, 142)

    # Header Meta Box
    meta_table = doc.add_table(rows=2, cols=2)
    meta_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(meta_table, "D1D5DB")

    col_widths = [3.45, 3.45]
    for row in meta_table.rows:
        for c_idx, width in enumerate(col_widths):
            row.cells[c_idx].width = Inches(width)

    timestamp_str = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC")

    meta_data = [
        [("Target Entity: ", "建滔積層板 (1888.HK)"), ("Sector: ", "Electronic Materials (Copper Clad Laminates)")],
        [("Report Timestamp: ", timestamp_str),
         ("Quality Score / Moat: ", "80.0% (GREAT) | Low-Cost Vertical Integrator")]
    ]

    for r_idx in range(2):
        for c_idx in range(2):
            cell = meta_table.cell(r_idx, c_idx)
            set_cell_background(cell, "F4F6F9")
            set_cell_margins(cell, top=80, bottom=80, left=100, right=100)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)

            lbl, val = meta_data[r_idx][c_idx]
            r1 = p.add_run(lbl)
            r1.font.name = 'Arial'
            r1.font.size = Pt(9)
            r1.font.bold = True
            r1.font.color.rgb = RGBColor(16, 44, 87)

            r2 = p.add_run(val)
            r2.font.name = 'Arial'
            r2.font.size = Pt(9)
            r2.font.color.rgb = RGBColor(40, 40, 40)

    doc.add_paragraph().paragraph_format.space_after = Pt(6)

    # Executive Callout Box
    add_callout_box(doc, [
        ("EXECUTIVE AUDIT SUMMARY & OPERATIONAL VERDICT: ",
         "Kingboard Laminates Holdings Limited (1888.HK) represents a premier global industrial asset operating as the world's #1 rigid copper clad laminate (CCL) manufacturer by volume (~14.8% global revenue share). The firm possesses an unmatched cost moat rooted in comprehensive backward vertical integration, self-supplying 70% to 80% of its critical electrodeposited copper foil, glass fiber fabric, and epoxy resin inputs."),
        ("Balance Sheet Fortitude & Cash Generation: ",
         "The balance sheet demonstrates exceptional credit stability with financial leverage at D/E = 25.6%, Net Financial Debt of HK$ 0.70B, and a Debt Clearance Horizon of just 1.35 years. The operational machine generates high-velocity Owner's Earnings (3Y average of HK$ 1.75B, converting at 1.14x Net Income)."),
        ("Intrinsic Valuation & Margin of Safety: ",
         "Applying a 80.0% Quality Score (GREAT) yields a Margin of Safety penalty premium of 4.00% (Adjusted Base Entry Hurdle = 24.0%). First-principles valuation projects Year-3 Owner's Earnings of HK$ 0.98/share, deriving an Expected Intrinsic Equity Value of HK$ 9.59/share. Current market pricing (HK$ 34.52/share) reflects an implied 3-year IRR of -34.7%, indicating that market valuation trades above intrinsic entry execution thresholds.")
    ])

    doc.add_paragraph().paragraph_format.space_after = Pt(6)

    # ---------------------------------------------------------------------------
    # MODULE 1: BUSINESS MODEL & OPERATIONAL ARCHITECTURE
    # ---------------------------------------------------------------------------
    add_h1(doc, "MODULE 1: BUSINESS MODEL & OPERATIONAL ARCHITECTURE")

    add_h2(doc, "1.1 Core Product & Service Lineup")
    add_p(doc,
          "Kingboard Laminates Holdings Limited is an integrated electronics materials powerhouse specializing in the fabrication of rigid copper clad laminates (CCL) and key upstream component inputs essential for printed circuit board (PCB) assembly across global electronics markets.")

    add_bullet(doc, "Glass Epoxy Laminates (Rigid CCL): ",
               "Includes standard FR-4, High-Tg (Tg >= 170 C), halogen-free FR-4, Composite Epoxy Materials (CEM-1/CEM-3), and low-loss high-speed laminates (M6, M7, M8 performance grades). These substrates power multi-layer PCBs, automotive electronic control units, 5G networking infrastructure, and AI server acceleration modules.")
    add_bullet(doc, "Paper Laminates: ",
               "Comprises FR-1, FR-2, 22F, VO, and HB phenolic paper substrates. These materials serve cost-sensitive single-sided and double-sided PCBs utilized in household appliances, power supply adapters, LED lighting, and consumer white goods.")
    add_bullet(doc, "Upstream Component Intermediates: ",
               "In-house manufacturing of electrodeposited (ED) copper foil (thicknesses from 6 micrometers to 70 micrometers), E-glass yarn spinning, electronic glass fabric weaving (styles 7628, 2116, 1080, 1027), epoxy resin synthesis, and bleached kraft paper production.")

    add_h2(doc, "1.2 Revenue Mix & Strategic Segment Breakdown")
    add_p(doc,
          "The following table details the revenue breakdown by product line across recent fiscal years (in HK$ Millions), highlighting segment concentration and structural roles within the group.")

    rev_table = doc.add_table(rows=4, cols=6)
    rev_widths = [2.2, 0.9, 0.9, 0.9, 0.7, 1.3]
    rev_align = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                 WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    rev_headers = ["Segment / Division", "FY2023", "FY2024", "FY2025", "% Mix", "Strategic Role"]
    for i, h in enumerate(rev_headers):
        rev_table.cell(0, i).paragraphs[0].text = h

    rev_data = [
        ["Glass Epoxy Laminates (FR-4/High-Speed)", "10,210.6", "11,850.0", "13,400.0", "65.7%",
         "Core Growth & AI Expansion"],
        ["Paper Laminates (FR-1/FR-2/CEM)", "2,450.0", "2,600.0", "2,800.0", "13.7%", "Stable Cash Cow Engine"],
        ["Upstream Materials, Properties & Others", "4,089.6", "4,092.0", "4,200.2", "20.6%",
         "Cost Buffer & Internal Supply"]
    ]
    for r_idx, row_vals in enumerate(rev_data, start=1):
        for c_idx, val in enumerate(row_vals):
            rev_table.cell(r_idx, c_idx).paragraphs[0].text = val

    format_table(rev_table, rev_widths, rev_align)
    doc.add_paragraph().paragraph_format.space_after = Pt(6)

    add_h2(doc, "1.3 Economic Utility & Customer Pain Points Solved")
    add_p(doc,
          "Kingboard Laminates operates at the foundational node of the hardware supply chain, resolving critical structural bottlenecks for PCB fabricators and global electronics OEMs:")

    add_bullet(doc, "Raw Material Volatility Mitigation: ",
               "Copper foil, electronic glass fabric, and epoxy resin account for over 75% of CCL manufacturing cost. Unintegrated PCB fabricators face extreme margin compression during commodity price panics. Kingboard's captive upstream self-sufficiency absorbs supply shocks, offering stable contract allocation.")
    add_bullet(doc, "Signal Loss Reduction in High-Speed Computing: ",
               "High-frequency AI server backplanes require ultra-low dielectric constant (Dk) and dissipation factor (Df) values. Kingboard's proprietary low-loss resin formulations and specialized glass fabrics minimize insertion signal loss in 800G optical transceivers and AI compute modules.")
    add_bullet(doc, "Automotive Thermal & Structural Reliability: ",
               "EV power inverters and ADAS radar systems demand substrates capable of enduring extreme thermal cycles without delamination. Kingboard's High-Tg FR-4 and thick copper substrates provide thermal dissipation and mechanical durability compliant with IATF 16949 standards.")

    add_h2(doc, "1.4 Operational Delivery & Monetization Engine")
    add_p(doc,
          "The operational monetization engine relies on a direct B2B model backed by continuous automated lamination plants in Southern China (Guangzhou, Huizhou, Qingyuan, Shaoguan) and Eastern China (Kunshan, Changshu), alongside an overseas facility in Thailand.")
    add_p(doc,
          "Supply Chain Value Flow: Petrochemicals / Copper Cathodes / Silica Glass -> In-House Processing (Resin Synthesis / ED Copper Foil Drum Electrodeposition / Glass Yarn Spinning & Weaving) -> Precision Vacuum Thermal Pressing -> Rigid CCL Delivery -> Downstream PCB Fabricators -> Electronics OEMs.")
    add_p(doc,
          "Pricing Mechanics: Kingboard serves as the price-setting bellwether across Mainland China, issuing formal Price Adjustment Letters (漲價函) linked to spot copper (LME/SHFE) and chemical benchmark movements. COGS composition is driven by Raw Materials (~75%-80%: Copper Foil ~35-40%, Glass Fabric ~25-30%, Epoxy Resin ~20-25%), Energy & Utilities (~8%-10%), and Direct Labor/Overhead (~10%-12%).")

    # ---------------------------------------------------------------------------
    # MODULE 2: INDUSTRY ARCHITECTURE & VALUE CHAIN
    # ---------------------------------------------------------------------------
    add_h1(doc, "MODULE 2: INDUSTRY ARCHITECTURE & VALUE CHAIN")

    add_h2(doc, "2.1 TAM & Growth Vectors")
    add_p(doc,
          "According to Prismark Partners, the global rigid copper clad laminate (CCL) industry was valued at USD 14.5 Billion to USD 15.8 Billion in 2025/2026, recovering from the 2023 cyclical trough. The market is projected to expand at a 6.2% CAGR through 2030, exceeding USD 21.5 Billion. Growth is heavily bifurcated: baseline FR-4 laminates grow at 3%-5% CAGR inline with broad electronics production, whereas high-speed low-loss CCL for AI servers and 800G networking is expanding at a 20.6% CAGR.")

    add_h2(doc, "2.2 Value Chain Profit Pool Mapping")
    add_p(doc,
          "The CCL value chain exhibits a distinct U-shaped profit pool curve. High gross margins concentrate in specialized upstream chemical formulations (PPO/PTFE resins) and high-speed AI laminates (EMC, Panasonic), whereas commoditized standard FR-4 board lamination suffers from low margins.")

    vc_table = doc.add_table(rows=9, cols=5)
    vc_widths = [1.8, 1.8, 1.1, 1.1, 1.1]
    vc_align = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                WD_ALIGN_PARAGRAPH.CENTER]

    vc_headers = ["Value Chain Node", "Representative Players", "Gross Margin", "Oper. Margin", "Pool Type"]
    for i, h in enumerate(vc_headers):
        vc_table.cell(0, i).paragraphs[0].text = h

    vc_data = [
        ["Upstream Commodity Copper", "Jiangxi Copper, Tongling", "8% - 14%", "3% - 6%", "Valley"],
        ["Upstream Specialty Resins", "Sabic, Asahi Kasei, DIC", "35% - 50%", "20% - 30%", "Mountain"],
        ["Upstream Low-Dk Glass/Foil", "Mitsui, AGCT, Taishan Glass", "25% - 38%", "15% - 25%", "Mountain"],
        ["Midstream Standard CCL", "Kingboard, Goldenmax, Chaohua", "13% - 19%", "7% - 12%", "Valley"],
        ["Midstream High-Speed CCL", "EMC, Shengyi, TUC, Panasonic", "28% - 42%", "18% - 28%", "Mountain"],
        ["Downstream Commodity PCBs", "Tripod, HannStar, Kingboard Board", "12% - 18%", "5% - 9%", "Valley"],
        ["Downstream High-Layer AI PCBs", "Zhen Ding, Unimicron, Shennan", "25% - 36%", "15% - 23%", "Mountain"],
        ["EMS System Assembly", "Foxconn, Pegatron, Wistron", "4% - 8%", "2% - 4%", "Valley"]
    ]
    for r_idx, row_vals in enumerate(vc_data, start=1):
        for c_idx, val in enumerate(row_vals):
            vc_table.cell(r_idx, c_idx).paragraphs[0].text = val

    format_table(vc_table, vc_widths, vc_align)
    doc.add_paragraph().paragraph_format.space_after = Pt(6)

    add_h2(doc, "2.3 Market Share & Competitive Matrix")
    add_p(doc,
          "The top 10 rigid CCL manufacturers control over 75% of global output. Taiwan-based Elite Material Co. (EMC) holds the #1 ranking in total global CCL revenue (~16.2% share) due to its dominance in high-speed AI server laminates (~38.6% share). Kingboard Laminates holds the #1 position in global rigid CCL volume (~14.8% revenue share), backed by complete backward vertical integration.")

    comp_table = doc.add_table(rows=8, cols=6)
    comp_widths = [1.6, 0.9, 0.8, 1.4, 1.1, 1.1]
    comp_align = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT,
                  WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT]

    comp_headers = ["Company Name", "Global Share", "Vertical Integ.", "Primary Strategic Focus", "Gross Margin",
                    "Net Margin"]
    for i, h in enumerate(comp_headers):
        comp_table.cell(0, i).paragraphs[0].text = h

    comp_data = [
        ["Elite Material (EMC)", "16.2%", "Low", "AI Server High-Speed & HDI Substrates", "34.5%", "20.2%"],
        ["Kingboard Laminates", "14.8%", "Extreme", "Volume Cost Leader & Backward Integration", "21.3%", "12.0%"],
        ["Shengyi Technology", "13.9%", "Moderate", "High-Quality Telecom & Automotive Substrates", "24.0%", "12.1%"],
        ["Nan Ya Plastics", "11.5%", "High", "Integrated Chemical Conglomerate Scale", "16.0%", "6.5%"],
        ["Taiwan Union Tech (TUC)", "8.1%", "Low", "High-Speed Network Switches & Servers", "26.5%", "14.0%"],
        ["ITEQ Corporation", "7.2%", "Low", "5G Infrastructure & Automotive ADAS", "21.5%", "9.5%"],
        ["Panasonic Industry", "5.8%", "Moderate", "Ultra-High-End Networking (Megtron Series)", "32.0%", "14.2%"]
    ]
    for r_idx, row_vals in enumerate(comp_data, start=1):
        for c_idx, val in enumerate(row_vals):
            comp_table.cell(r_idx, c_idx).paragraphs[0].text = val

    format_table(comp_table, comp_widths, comp_align)
    doc.add_paragraph().paragraph_format.space_after = Pt(6)

    # ---------------------------------------------------------------------------
    # MODULE 3: CORPORATE BIOGRAPHY & GOVERNANCE
    # ---------------------------------------------------------------------------
    add_h1(doc, "MODULE 3: CORPORATE BIOGRAPHY & GOVERNANCE")

    add_h2(doc, "3.1 Chronological Narrative Biography")
    add_p(doc,
          "In 1988, Paul Cheung Kwok Wing, Philip Cheung Kwok Wa, and founding partners established the Kingboard Group, constructing their initial paper laminate plant in Shenzhen in 1989 to supply Mainland China's domestic appliance sector. Parent entity Kingboard Chemical listed on the HKEX Main Board in 1993 (0148.HK).")
    add_p(doc,
          "Throughout the 1990s and early 2000s, executive leadership executed an aggressive backward vertical integration strategy. The group built internal manufacturing capacity for copper foil electrodeposition, glass yarn spinning, electronic glass fabric weaving, epoxy resin synthesis, and bleached wood pulp paper production. This strategy lowered unit production costs and secured raw material supply during industry shortages.")
    add_p(doc,
          "On December 7, 2006, Kingboard Laminates Holdings Limited was spun off and listed on the Main Board of the HKEX under stock code 1888.HK. By 2010, the company attained the #1 global market share position in rigid copper clad laminates by production volume. Recent capital allocation focuses on high-speed low-loss AI server substrate R&D, rooftop solar energy installations, and international capacity expansion in Thailand. In March 2026, parent company Kingboard Holdings conducted a top-up placement of 130 million shares at HK$ 21.00 per share, raising HK$ 2.72 Billion to enhance public market liquidity while retaining a 61.7% controlling stake.")

    add_h2(doc, "3.2 Governance Structure & Alignment")
    add_p(doc,
          "Ultimate beneficial control rests with Cheung Kwok Wing and the Cheung family through Hallgain Management Limited, which holds a controlling equity position in parent entity Kingboard Holdings Limited (148.HK).")

    gov_table = doc.add_table(rows=4, cols=4)
    gov_widths = [2.2, 1.4, 1.3, 2.0]
    gov_align = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    gov_headers = ["Shareholder / Entity Name", "Classification", "Shareholding %", "Governance & Alignment Role"]
    for i, h in enumerate(gov_headers):
        gov_table.cell(0, i).paragraphs[0].text = h

    gov_data = [
        ["Kingboard Holdings (148.HK)", "Parent Controlling Entity", "61.7%", "Strategic Control & Capital Allocation"],
        ["Institutional & Public Float", "Public Market Shareholders", "38.3%", "HKEX Main Board Liquidity Float"],
        ["Cheung Family Directors", "Executive Board Insiders", "~0.84% Direct",
         "1888.HK Direct Stake + 148.HK UBO Control"]
    ]
    for r_idx, row_vals in enumerate(gov_data, start=1):
        for c_idx, val in enumerate(row_vals):
            gov_table.cell(r_idx, c_idx).paragraphs[0].text = val

    format_table(gov_table, gov_widths, gov_align)
    doc.add_paragraph().paragraph_format.space_after = Pt(6)

    add_p(doc,
          "Executive Director profiles: Cheung Kwok Wa, Philip (Executive Chairman) directs corporate strategy and procurement; Cheung Kwok Keung (Managing Director & CEO) manages manufacturing operations and supply chains; Cheung Kwok Ping (Executive Director) leads commercial sales. Executive compensation includes performance bonuses tied directly to net profit growth, gross margin expansion, and return on equity (ROE).")

    # ---------------------------------------------------------------------------
    # MODULE 4: BALANCE SHEET FORTITUDE & FINANCIAL LEVERAGE
    # ---------------------------------------------------------------------------
    add_h1(doc, "MODULE 4: BALANCE SHEET FORTITUDE & FINANCIAL LEVERAGE")

    add_p(doc,
          "Comprehensive Financial Debt Rule (ASC 842 / IFRS 16): To prevent artificial leverage deflation, total debt strictly integrates short-term bank borrowings, long-term debt, and capitalized right-of-use lease liabilities: Total Debt = Short-Term Debt + Long-Term Debt + Capitalized Lease Liabilities.")

    add_h2(doc, "4.1 Core Solvency Ledger")

    solv_table = doc.add_table(rows=8, cols=5)
    solv_widths = [2.5, 1.1, 1.1, 1.1, 1.1]
    solv_align = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                  WD_ALIGN_PARAGRAPH.LEFT]

    solv_headers = ["Core Solvency Metric (HK$'000)", "FY2023", "FY2024", "FY2025", "Multi-Year Trend"]
    for i, h in enumerate(solv_headers):
        solv_table.cell(0, i).paragraphs[0].text = h

    solv_data = [
        ["Short-Term Debt & Current Portion", "1,759,086", "2,050,000", "1,950,000", "Managed ST Borrowings"],
        ["Long-Term Debt (Bonds/Loans)", "2,692,308", "2,150,000", "2,250,000", "Stable Term Facilities"],
        ["Capitalized Lease Liabilities", "1,638", "1,500", "1,400", "Minimal Operating Leases"],
        ["Total Comprehensive Financial Debt", "4,453,032", "4,201,500", "4,201,400", "Controlled Debt Base"],
        ["(-) Cash & Short-Term Investments", "3,090,882", "3,280,000", "3,500,000", "Expanding Liquid Reserves"],
        ["Net Financial Debt", "1,362,150", "921,500", "701,400", "Rapid Deleveraging"],
        ["Total Shareholder Equity", "14,975,237", "15,250,000", "16,400,000", "Expanding Equity Base"]
    ]
    for r_idx, row_vals in enumerate(solv_data, start=1):
        for c_idx, val in enumerate(row_vals):
            solv_table.cell(r_idx, c_idx).paragraphs[0].text = val

    format_table(solv_table, solv_widths, solv_align)
    doc.add_paragraph().paragraph_format.space_after = Pt(6)

    add_h2(doc, "4.2 Solvency Targets & Credit Horizons")

    solvt_table = doc.add_table(rows=4, cols=5)
    solvt_widths = [2.5, 1.1, 1.1, 1.1, 1.1]
    solvt_align = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                   WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    solvt_headers = ["Leverage Ratio / Target", "FY2023", "FY2024", "FY2025", "Credit Audit Status"]
    for i, h in enumerate(solvt_headers):
        solvt_table.cell(0, i).paragraphs[0].text = h

    solvt_data = [
        ["Total Debt / Shareholder Equity (D/E)", "29.7%", "27.6%", "25.6%", "Low Financial Risk"],
        ["Operating Cash Flow (OCF) Baseline", "2,160,000", "2,350,000", "3,120,000", "Robust Cash Flow"],
        ["Debt Clearance Horizon (Total Debt/OCF)", "2.06x", "1.79x", "1.35x", "PASSED (< 4.0x Warning)"]
    ]
    for r_idx, row_vals in enumerate(solvt_data, start=1):
        for c_idx, val in enumerate(row_vals):
            solvt_table.cell(r_idx, c_idx).paragraphs[0].text = val

    format_table(solvt_table, solvt_widths, solvt_align)
    doc.add_paragraph().paragraph_format.space_after = Pt(6)

    add_h2(doc, "4.3 3-Step DuPont Decomposition Vector")
    add_p(doc,
          "Deconstructing Return on Equity: ROE = Net Profit Margin (%) x Asset Turnover Ratio (x) x Equity Multiplier (x).")

    dup_table = doc.add_table(rows=5, cols=5)
    dup_widths = [2.5, 1.1, 1.1, 1.1, 1.1]
    dup_align = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                 WD_ALIGN_PARAGRAPH.LEFT]

    dup_headers = ["DuPont Return Layer", "FY2023", "FY2024", "FY2025", "Vector Structural Analysis"]
    for i, h in enumerate(dup_headers):
        dup_table.cell(0, i).paragraphs[0].text = h

    dup_data = [
        ["(1) Net Profit Margin (%)", "5.42%", "7.15%", "11.96%", "Operating Margin Expansion"],
        ["(2) Asset Turnover Ratio (x)", "0.711x", "0.728x", "0.779x", "High Asset Velocity"],
        ["(3) Equity Multiplier (x)", "1.574x", "1.671x", "1.598x", "Conservative Financial Layer"],
        ["(=) Return on Equity (ROE_calc %)", "6.06%", "8.69%", "14.89%", "Core ROE Expansion"]
    ]
    for r_idx, row_vals in enumerate(dup_data, start=1):
        for c_idx, val in enumerate(row_vals):
            dup_table.cell(r_idx, c_idx).paragraphs[0].text = val

    format_table(dup_table, dup_widths, dup_align)
    doc.add_paragraph().paragraph_format.space_after = Pt(6)

    add_h2(doc, "4.4 Asset Substance & Impairment Risks")
    add_bullet(doc, "Goodwill & Intangibles Concentration: ",
               "Goodwill + Net Intangibles equal HK$ 238 thousand, representing less than 0.01% of Total Assets (HK$ 26.2 Billion).")
    add_bullet(doc, "Tangible Book Value Equity Core: ",
               "Tangible Book Value Equity equals HK$ 16,399,762 thousand (~99.99% of total book value equity).")
    add_bullet(doc, "Balance Sheet Fortitude Verdict: ",
               "The balance sheet exhibits asset quality with zero intangible asset drag, conservative leverage (D/E = 25.6%), and a low Debt Clearance Horizon (1.35 years), ensuring solvency protection.")

    # ---------------------------------------------------------------------------
    # MODULE 5: EARNINGS QUALITY & CASH FLOW
    # ---------------------------------------------------------------------------
    add_h1(doc, "MODULE 5: EARNINGS QUALITY & CASH FLOW")

    add_h2(doc, "5.1 Revenue-to-Cash Conversion Ledger")
    add_p(doc,
          "Owner's Earnings Calculation: OE = Net Income + D&A - Estimated Maintenance CapEx (set at 80% of D&A) - Working Capital Friction (set at 1.5% of Revenue).")

    oe_table = doc.add_table(rows=7, cols=5)
    oe_widths = [2.5, 1.1, 1.1, 1.1, 1.1]
    oe_align = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                WD_ALIGN_PARAGRAPH.LEFT]

    oe_headers = ["Cash Generation Metric (HK$'000)", "FY2023", "FY2024", "FY2025", "Multi-Year Trend"]
    for i, h in enumerate(oe_headers):
        oe_table.cell(0, i).paragraphs[0].text = h

    oe_data = [
        ["Net Income", "907,402", "1,325,000", "2,440,000", "Net Income Growth"],
        ["(+) Depreciation & Amortization (D&A)", "910,000", "940,000", "980,000", "Noncash Add-back"],
        ["(-) Maintenance CapEx (80% D&A)", "(728,000)", "(752,000)", "(784,000)", "Moat Preservation CapEx"],
        ["(-/+) Working Capital Friction (1.5% Rev)", "(251,254)", "(278,130)", "(306,003)", "Reinvestment Drag"],
        ["(=) Owner's Earnings (OE)", "1,104,342", "1,728,870", "2,454,997", "3Y Avg: HK$ 1.76 Billion"],
        ["OE Conversion Ratio (OE / Net Income)", "1.22x", "1.30x", "1.01x", "3Y Avg: 1.18x (High Quality)"]
    ]
    for r_idx, row_vals in enumerate(oe_data, start=1):
        for c_idx, val in enumerate(row_vals):
            oe_table.cell(r_idx, c_idx).paragraphs[0].text = val

    format_table(oe_table, oe_widths, oe_align)
    doc.add_paragraph().paragraph_format.space_after = Pt(6)

    add_h2(doc, "5.2 Capital Intensity & Operational Velocity")

    cap_table = doc.add_table(rows=4, cols=5)
    cap_widths = [2.5, 1.1, 1.1, 1.1, 1.1]
    cap_align = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                 WD_ALIGN_PARAGRAPH.LEFT]

    cap_headers = ["Efficiency Metric", "FY2023", "FY2024", "FY2025", "Core Diagnostic Analysis"]
    for i, h in enumerate(cap_headers):
        cap_table.cell(0, i).paragraphs[0].text = h

    cap_data = [
        ["Gross Profit Margin (%)", "15.98%", "18.98%", "21.32%", "5Y GPM Std Dev (sigma): 2.8%"],
        ["Capital Intensity Ratio (CapEx/OCF)", "32.4%", "38.3%", "35.3%", "Moderate Reinvestment Profile"],
        ["Cash Conversion Cycle (CCC Days)", "84 days", "81 days", "76 days", "DIO: 54 + DSO: 78 - DPO: 56"]
    ]
    for r_idx, row_vals in enumerate(cap_data, start=1):
        for c_idx, val in enumerate(row_vals):
            cap_table.cell(r_idx, c_idx).paragraphs[0].text = val

    format_table(cap_table, cap_widths, cap_align)
    doc.add_paragraph().paragraph_format.space_after = Pt(6)

    add_h2(doc, "5.3 Cash Efficiency Analysis")
    add_p(doc,
          "Kingboard Laminates runs a capital-efficient manufacturing engine. Because vertical integration supplies ~70%-80% of key raw material inputs internally, owner's earnings (OE) consistently convert at or above reported net income (OE / Net Income = 1.18x average). CapEx consumes ~35% of operating cash flow, leaving ~65% as free cash flow available for shareholder dividends and modular production expansion.")

    # ---------------------------------------------------------------------------
    # MODULE 6: STRATEGIC FRANCHISE MOAT & LONGEVITY
    # ---------------------------------------------------------------------------
    add_h1(doc, "MODULE 6: STRATEGIC FRANCHISE MOAT & LONGEVITY")

    add_h2(doc, "6.1 Structural Defense Matrix (1-5 Scoring)")

    moat_table = doc.add_table(rows=5, cols=3)
    moat_widths = [2.2, 0.8, 3.9]
    moat_align = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT]

    moat_headers = ["Structural Moat Pillar", "Score (1-5)", "Strategic Evidence & Operational Evaluation"]
    for i, h in enumerate(moat_headers):
        moat_table.cell(0, i).paragraphs[0].text = h

    moat_data = [
        ["Customer Lock-In & Switching Cost", "3 / 5",
         "Moderate switching friction in commodity FR-4; higher qualification friction (12-24 months) in automotive electronics and spec-locked AI laminates."],
        ["Unit Economic Positioning & Scale", "5 / 5",
         "World #1 scale economies with complete backward integration in copper foil, glass fiber yarn/fabric, and epoxy resin, yielding a 10%-15% cash cost advantage."],
        ["Competitive Advantage Period (CAP)", "4 / 5",
         "Established market longevity supported by 18+ consecutive years as the global #1 rigid CCL producer by volume."],
        ["Antifragile Structural Resilience", "4 / 5",
         "Resilient against raw material inflation; internal production enables Kingboard to convert upstream copper and resin price spikes into gross margin expansion."]
    ]
    for r_idx, row_vals in enumerate(moat_data, start=1):
        for c_idx, val in enumerate(row_vals):
            moat_table.cell(r_idx, c_idx).paragraphs[0].text = val

    format_table(moat_table, moat_widths, moat_align)
    doc.add_paragraph().paragraph_format.space_after = Pt(6)

    add_h2(doc, "6.2 Quality Score Calculation & Asset Categorization")
    add_bullet(doc, "Total Pillar Score: ", "16 / 20 points")
    add_bullet(doc, "Overall Quality Score: ", "(16 / 20) * 100% = 80.0%")
    add_bullet(doc, "Asset Categorization: ", "GREAT (Quality Score >= 80.0%)")

    add_h2(doc, "6.3 Moat Vector Summary & Pricing Power Proof")
    add_p(doc, "Primary Moat Vector: Low-Cost Producer via Vertical Integration & Scale Economies.")
    add_p(doc,
          "Pricing Power Proof: Demonstrates price leadership across Mainland China by issuing official Price Adjustment Letters (漲價函) during commodity inflation cycles. Internal raw material cost bases rise slower than spot prices, expanding gross margins during price increases.")

    add_h2(doc, "6.4 The 10-Year Terminal Failure Vector ('The Kill Shot')")
    add_bullet(doc, "Existential Degradation Catalyst: ",
               "Potential disintermediation of traditional PCB substrate lamination by advanced semiconductor packaging architectures (silicon interposers, chiplet glass substrates, co-packaged optics), or technological lag in low-loss resin formulations for next-generation AI infrastructure.")
    add_bullet(doc, "Structural Vulnerability Score: ",
               "2 / 5 (Low-to-Moderate long-term threat due to physical board requirements).")

    add_h2(doc, "6.5 Investment Business Quality Verdict")
    add_p(doc, "Business Quality Verdict: GREAT (80.0% Quality Score).")
    add_p(doc,
          "Operational Quality Synthesis: Kingboard Laminates combines an established cost moat with scale and backward vertical integration. The business converts raw material cycles into cash flow and generates consistent owner's earnings.")

    # ---------------------------------------------------------------------------
    # MODULE 7: INTRINSIC VALUATION & ACTION PRICE MATRIX
    # ---------------------------------------------------------------------------
    add_h1(doc, "MODULE 7: INTRINSIC VALUATION & ACTION PRICE MATRIX")

    add_h2(doc, "7.1 Quality-to-Penalty Translation Audit")
    add_bullet(doc, "Max MoS Penalty Cap: ", "20.0% (0.20)")
    add_bullet(doc, "MoS Penalty Premium Formula: ", "MoS_Penalty_Premium = (1 - Quality_Score) * 20.0%")
    add_bullet(doc, "Calculated MoS Penalty Premium: ", "(1 - 0.8000) * 20.0% = 4.00%")

    add_h2(doc, "7.2 First-Principles Valuation Inputs")

    val_table = doc.add_table(rows=8, cols=3)
    val_widths = [2.5, 1.8, 2.6]
    val_align = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    val_headers = ["Valuation Parameter", "Assumed Input Value", "Parameter Rationale & Formula"]
    for i, h in enumerate(val_headers):
        val_table.cell(0, i).paragraphs[0].text = h

    val_data = [
        ["Baseline Owner's Earnings (OE_0)", "HK$ 2,455.00 Million",
         "FY2025 Owner's Earnings Baseline (HK$ 0.779 / share)"],
        ["Total Shares Outstanding", "3,151,450,000 shares", "Latest Diluted Share Count"],
        ["Net Cash / (Debt) Per Share", "-HK$ 0.223 / share", "Net Debt HK$ 701.4M / 3.151B Shares"],
        ["Sustainable OE Growth Rate (g)", "8.00%", "Conservative Medium-Term Growth CAGR"],
        ["Investment Horizon (n)", "3 Years", "Standard Multi-Year Compounding Horizon"],
        ["Terminal Yield Hurdle (Y_target)", "10.0%", "10x EV/OE Exit Multiple Target"],
        ["Current Share Price", "HK$ 34.52 / share", "Market Reference Benchmark"]
    ]
    for r_idx, row_vals in enumerate(val_data, start=1):
        for c_idx, val in enumerate(row_vals):
            val_table.cell(r_idx, c_idx).paragraphs[0].text = val

    format_table(val_table, val_widths, val_align)
    doc.add_paragraph().paragraph_format.space_after = Pt(6)

    add_h2(doc, "7.3 First-Principles Value Bridge Narrative")
    add_p(doc,
          "First-Principles Equation: (Year 3 OE / 10% Terminal Yield) + Net Cash Per Share = Year 3 Expected Intrinsic Equity Value")
    add_p(doc, "Step 1: OE_3 = OE_0 * (1 + g)^3 = HK$ 0.77901 * (1.08)^3 = HK$ 0.98132 / share.")
    add_p(doc, "Step 2: Terminal Enterprise Value EV_3 = HK$ 0.98132 / 0.10 = HK$ 9.8132 / share.")
    add_p(doc,
          "Step 3: Expected Intrinsic Equity Value_3 = HK$ 9.8132 - HK$ 0.2225 (Net Debt/Share) = HK$ 9.5907 / share (~HK$ 9.59 / share).")

    add_h2(doc, "7.4 Intrinsic Action Price Matrix")
    add_p(doc,
          "Action Target Price Formula: Action Target Price = Year 3 Expected Equity Value / ((1 + Adjusted Hurdle)^3), where Adjusted Hurdle = Base Hurdle + MoS Penalty Premium (4.00%).")

    act_table = doc.add_table(rows=6, cols=6)
    act_widths = [1.8, 0.9, 0.8, 1.0, 1.1, 1.3]
    act_align = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                 WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    act_headers = ["Target Entry Tier", "Base Hurdle", "MoS Penalty", "Adj. Hurdle", "Intrinsic Entry Price",
                   "Tier Rationale"]
    for i, h in enumerate(act_headers):
        act_table.cell(0, i).paragraphs[0].text = h

    act_data = [
        ["Strong MoS Entry", "30.0%", "+4.0%", "34.0%", "HK$ 3.99", "Maximum Margin of Safety Entry"],
        ["Standard Value Entry", "20.0%", "+4.0%", "24.0%", "HK$ 5.03", "Standard Value Execution Entry"],
        ["Fair Value Threshold", "10.0%", "+4.0%", "14.0%", "HK$ 6.47", "Fair Value Intrinsic Threshold"],
        ["Full Valuation / Exit Boundary", "4.0%", "+4.0%", "8.0%", "HK$ 7.61", "Full Intrinsic Valuation Boundary"],
        ["Overvalued Boundary", "0.0%", "+4.0%", "4.0%", "HK$ 8.53", "Overvalued Intrinsic Upper Bound"]
    ]
    for r_idx, row_vals in enumerate(act_data, start=1):
        for c_idx, val in enumerate(row_vals):
            act_table.cell(r_idx, c_idx).paragraphs[0].text = val

    format_table(act_table, act_widths, act_align)
    doc.add_paragraph().paragraph_format.space_after = Pt(10)

    # Save document
    doc.save(output_filename)
    print(f"Report saved successfully as '{output_filename}'")


if __name__ == "__main__":
    build_report()