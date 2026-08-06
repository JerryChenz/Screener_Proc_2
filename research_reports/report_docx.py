import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import parse_xml, OxmlElement
from docx.oxml.ns import nsdecls, qn


def set_cell_background(cell, fill_hex):
    """Sets the background color of a table cell."""
    shading_elm = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading_elm)


def set_cell_margins(cell, top=100, bottom=100, left=120, right=120):
    """Sets internal cell margins (padding) in dxa (1 pt = 20 dxa)."""
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{m}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)


def set_cell_borders(cell, top=None, bottom=None, left=None, right=None):
    """Sets explicit borders on a cell."""
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    borders = {'top': top, 'bottom': bottom, 'left': left, 'right': right}
    for b_name, b_val in borders.items():
        if b_val is not None:
            node = OxmlElement(f'w:{b_name}')
            node.set(qn('w:val'), b_val.get('val', 'single'))
            node.set(qn('w:sz'), str(b_val.get('sz', 4)))
            node.set(qn('w:space'), '0')
            node.set(qn('w:color'), b_val.get('color', 'auto'))
            tcBorders.append(node)
        else:
            node = OxmlElement(f'w:{b_name}')
            node.set(qn('w:val'), 'nil')
            tcBorders.append(node)
    tcPr.append(tcBorders)


def add_p(doc, text="", style=None, align=WD_ALIGN_PARAGRAPH.LEFT, space_before=0, space_after=4, line_spacing=1.15,
          bold=False, italic=False, color_rgb=(40, 40, 40), font_size=10):
    """Helper function to create styled paragraphs."""
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = line_spacing

    if text:
        run = p.add_run(text)
        run.bold = bold
        run.italic = italic
        run.font.name = 'Arial'
        run.font.size = Pt(font_size)
        run.font.color.rgb = RGBColor(*color_rgb)
    return p


def add_h1(doc, text):
    """Creates Heading 1 with Primary Accent color and bottom border."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True

    run = p.add_run(text)
    run.bold = True
    run.font.name = 'Arial'
    run.font.size = Pt(15)
    run.font.color.rgb = RGBColor(16, 44, 87)  # Deep Navy

    # Add bottom border XML
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="4" w:color="102C57"/></w:pBdr>')
    pPr.append(pBdr)
    return p


def add_h2(doc, text):
    """Creates Heading 2 with Secondary Accent color."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True

    run = p.add_run(text)
    run.bold = True
    run.font.name = 'Arial'
    run.font.size = Pt(12.5)
    run.font.color.rgb = RGBColor(53, 89, 142)  # Slate Blue
    return p


def add_h3(doc, text):
    """Creates Heading 3 with Primary Accent color."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True

    run = p.add_run(text)
    run.bold = True
    run.font.name = 'Arial'
    run.font.size = Pt(10.5)
    run.font.color.rgb = RGBColor(16, 44, 87)  # Deep Navy
    return p


def format_table(table, col_widths, col_alignments):
    """Applies institutional table formatting, zebra striping, and safety flags."""
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    # Header Row
    hdr_cells = table.rows[0].cells
    for i, cell in enumerate(hdr_cells):
        set_cell_background(cell, "102C57")  # Primary Accent
        set_cell_margins(cell, top=120, bottom=120, left=120, right=120)
        cell.width = col_widths[i]
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        for p in cell.paragraphs:
            p.alignment = col_alignments[i]
            for run in p.runs:
                run.font.name = 'Arial'
                run.font.size = Pt(9)
                run.font.bold = True
                run.font.color.rgb = RGBColor(255, 255, 255)

    # Header XML repeat & keep
    trPr = table.rows[0]._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))

    # Data Rows
    for r_idx, row in enumerate(table.rows[1:], start=1):
        trPr = row._tr.get_or_add_trPr()
        trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))

        bg_color = "F9FAFB" if r_idx % 2 == 1 else "FFFFFF"
        for c_idx, cell in enumerate(row.cells):
            set_cell_background(cell, bg_color)
            set_cell_margins(cell, top=100, bottom=100, left=120, right=120)
            cell.width = col_widths[c_idx]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

            # Subtle border
            border_spec = {'val': 'single', 'sz': 4, 'color': 'D1D5DB'}
            set_cell_borders(cell, top=border_spec, bottom=border_spec, left=border_spec, right=border_spec)

            for p in cell.paragraphs:
                p.alignment = col_alignments[c_idx]
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                for run in p.runs:
                    run.font.name = 'Arial'
                    run.font.size = Pt(9)
                    run.font.color.rgb = RGBColor(40, 40, 40)


def add_callout_box(doc, text, bold_prefix="EXECUTIVE VERDICT: "):
    """Creates a stylized full-width callout box with a thick left accent border."""
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    cell.width = Inches(6.9)

    set_cell_background(cell, "F0F4F8")  # Callout Background
    set_cell_margins(cell, top=140, bottom=140, left=160, right=160)

    # Left border thick (24 = 3pt), others nil
    left_bdr = {'val': 'single', 'sz': 24, 'color': '102C57'}
    set_cell_borders(cell, top=None, bottom=None, left=left_bdr, right=None)

    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.15

    run_b = p.add_run(bold_prefix)
    run_b.bold = True
    run_b.font.name = 'Arial'
    run_b.font.size = Pt(9.5)
    run_b.font.color.rgb = RGBColor(16, 44, 87)

    run_t = p.add_run(text)
    run_t.font.name = 'Arial'
    run_t.font.size = Pt(9.5)
    run_t.font.color.rgb = RGBColor(40, 40, 40)

    # Add safety spacing after callout
    add_p(doc, "", space_before=0, space_after=4)


def build_report(output_filename="700.HK_Equity_Research_Report.docx"):
    doc = Document()

    # Set document margins (0.8 inches = 57.6 pt)
    sections = doc.sections
    for section in sections:
        section.top_margin = Inches(0.8)
        section.bottom_margin = Inches(0.8)
        section.left_margin = Inches(0.8)
        section.right_margin = Inches(0.8)

    # Document Header Title
    add_p(doc, "INSTITUTIONAL EQUITY RESEARCH AUDIT", bold=True, color_rgb=(16, 44, 87), font_size=22, space_after=2)
    add_p(doc, "Tencent Holdings Limited (700.HK) | Forensic Value Chain & Intrinsic Valuation Report", bold=True,
          color_rgb=(53, 89, 142), font_size=11, space_after=8)

    # Meta Header Box
    meta_table = doc.add_table(rows=2, cols=2)
    meta_widths = [Inches(3.45), Inches(3.45)]
    meta_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT]

    row0 = meta_table.rows[0].cells
    row0[0].paragraphs[0].add_run("Target Entity: ").bold = True
    row0[0].paragraphs[0].add_run("Tencent Holdings Limited (700.HK)")
    row0[1].paragraphs[0].add_run("Sector / Industry: ").bold = True
    row0[1].paragraphs[0].add_run("Interactive Media, FinTech & Cloud Services")

    row1 = meta_table.rows[1].cells
    row1[0].paragraphs[0].add_run("Buy-Side Rating: ").bold = True
    row1[0].paragraphs[0].add_run("HOLD / HARVEST (Target Entry: 201.10 HKD)")
    row1[1].paragraphs[0].add_run("Quality Score / Moat: ").bold = True
    row1[1].paragraphs[0].add_run("90.0% (GREAT) | Social Network Effects")

    for row in meta_table.rows:
        for cell in row.cells:
            set_cell_background(cell, "F4F6F9")
            set_cell_margins(cell, top=80, bottom=80, left=100, right=100)
            bdr = {'val': 'single', 'sz': 4, 'color': 'D1D5DB'}
            set_cell_borders(cell, top=bdr, bottom=bdr, left=bdr, right=bdr)
            for p in cell.paragraphs:
                for run in p.runs:
                    run.font.name = 'Arial'
                    run.font.size = Pt(8.5)
                    run.font.color.rgb = RGBColor(40, 40, 40)

    add_p(doc, "", space_after=6)

    # Callout Box Summary
    add_callout_box(
        doc,
        "Tencent represents a world-class digital platform engine combining powerful social network switching costs with ultra-light capital reinvestment requirements. The platform converts accounting net income into Owner's Earnings at a 1.15x efficiency ratio while operating with a negative Cash Conversion Cycle (-58 days). However, at current market pricing of 390.00 HKD, the stock trades above its 3-year expected equity value of 365.16 HKD (-2.2% implied IRR), warranting a disciplined Hold stance until price pullbacks approach the 201.10 HKD standard entry threshold.",
        bold_prefix="EXECUTIVE STRATEGIC VERDICT: "
    )

    # ---------------------------------------------------------
    # MODULE 1
    # ---------------------------------------------------------
    add_h1(doc, "1. Business Model & Operational Architecture")
    add_h2(doc, "Core Product & Service Lineup")
    add_p(doc,
          "Tencent operates an integrated digital consumption and enterprise enablement stack anchored by the Weixin / WeChat and QQ communication networks. The operational architecture is divided into four primary pillars:")
    add_p(doc,
          "• Digital Content & Media Platforms: Subscription and streaming platforms including Tencent Music Entertainment (TME), Tencent Video, China Literature, and WeChat Video Accounts / Channels infrastructure.",
          space_before=2, space_after=2)
    add_p(doc,
          "• Interactive Entertainment (Gaming Engine): In-house studio networks (TiMi Studio Group, Lightspeed Studios, MoreFun Studios, Polaris Quest) and global publishing frameworks (Level Infinite). Core titles include Honour of Kings, Peacekeeper Elite, Delta Force, PUBG Mobile, VALORANT, and equity-backed titles like League of Legends and Brawl Stars.",
          space_before=2, space_after=2)
    add_p(doc,
          "• FinTech Infrastructure: Commercial payment clearing networks underpinning WeChat Pay (TenPay), wealth management platform Likatong, consumer credit engines (Lingqian通 / Micro-loans via WeBank), and merchant payment collection systems.",
          space_before=2, space_after=2)
    add_p(doc,
          "• Tencent Cloud & Enterprise AI Stack: Enterprise compute infrastructure (IaaS/PaaS/SaaS) including Tencent Meeting, WeCom, Tencent Docs, and the Hunyuan Foundation LLM architecture powering internal ad targeting algorithms and external B2B APIs.",
          space_before=2, space_after=4)

    add_h2(doc, "Revenue Mix & Division Structural Roles")

    rev_table = doc.add_table(rows=5, cols=4)
    rev_widths = [Inches(2.2), Inches(1.1), Inches(1.2), Inches(2.4)]
    rev_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    headers = ["Segment Division", "FY25 Rev (RMB B)", "Revenue Share (%)", "Strategic Structural Role"]
    for i, text in enumerate(headers):
        rev_table.rows[0].cells[i].paragraphs[0].text = text

    data_rev = [
        ["Value-Added Services (VAS)", "369.3", "49.1%", "High-margin cash engine (Gaming & Subscriptions)"],
        ["FinTech and Business Services", "229.4", "30.5%", "High-velocity transactional ecosystem & B2B cloud engine"],
        ["Marketing Services (Advertising)", "145.0", "19.3%", "High-operating-leverage ad inventory monetization"],
        ["Others (Production/Licensing)", "8.1", "1.1%", "Media content copyright licensing & secondary streams"]
    ]
    for r_idx, row_data in enumerate(data_rev, start=1):
        for c_idx, val in enumerate(row_data):
            rev_table.rows[r_idx].cells[c_idx].paragraphs[0].text = val

    format_table(rev_table, rev_widths, rev_aligns)
    add_p(doc, "", space_before=4, space_after=4)

    add_h2(doc, "Economic Utility & Pain Points Solved")
    add_p(doc,
          "Tencent addresses critical structural friction points across China's consumer and enterprise digital landscape. For retail consumers, the Weixin Super App framework eliminates app bloat and authentication overhead by embedding messaging, payments, public services, and Mini Program storefronts inside a single unified interface. For merchants and brand developers, Mini Programs eliminate high app-store commission fees and reduce customer acquisition costs (CAC) by tapping directly into native social viral loops. Enterprises leveraging the Hunyuan LLM and Tencent Cloud stack solve complex cross-border compliance and localized AI deployment bottlenecks without incurring custom infrastructure overhead.")

    # ---------------------------------------------------------
    # MODULE 2
    # ---------------------------------------------------------
    add_h1(doc, "2. Industry Architecture & Value Chain")
    add_h2(doc, "TAM & Structural Growth Vectors")
    add_p(doc,
          "Tencent operates across three intersecting mega-sectors in China's digital economy: Interactive Entertainment (RMB 325B domestic TAM, projected 10.6% CAGR), Digital Advertising (RMB 1.17T TAM, 8-12% CAGR driven by closed-loop Video Accounts integration), and Enterprise Cloud & FinTech Services ($13.4B quarterly cloud spend expanding at 24% YoY). Growth vectors are driven by enterprise AI agent deployments, cross-platform international gaming expansion under Level Infinite, and Mini Program e-commerce GMV monetization.")

    add_h2(doc, "Value Chain Profit Pool Mapping")
    vc_table = doc.add_table(rows=6, cols=4)
    vc_widths = [Inches(1.8), Inches(1.5), Inches(1.2), Inches(2.4)]
    vc_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT]

    vc_headers = ["Value Chain Node", "Key Operational Drivers", "Margin Profile", "Structural Profit Pool Status"]
    for i, text in enumerate(vc_headers):
        vc_table.rows[0].cells[i].paragraphs[0].text = text

    vc_data = [
        ["Raw Compute & Silicon", "Fabless GPU designs & foundries", "High Margin",
         "Concentrated power; capex intensive"],
        ["Content & Studio IP", "Game development & graphic rendering", "Variable", "Hit-or-miss risk; fragmented"],
        ["Cloud & AI Infrastructure", "Data center hosting & LLM compute", "Compressed",
         "Valley: Commoditized compute pricing"],
        ["Platform & Social Graph", "Identity, feed algorithms, Mini Programs", "Ultra High (>45%)",
         "Mountain: Maximum pricing power & moat"],
        ["Payment Clearing & FinTech", "Merchant processing & settlement", "Regulated Fee",
         "High volume; essential utility node"]
    ]
    for r_idx, row_data in enumerate(vc_data, start=1):
        for c_idx, val in enumerate(row_data):
            vc_table.rows[r_idx].cells[c_idx].paragraphs[0].text = val

    format_table(vc_table, vc_widths, vc_aligns)
    add_p(doc, "", space_before=4, space_after=4)

    add_h2(doc, "Market Share & Competitive Matrix")
    mkt_table = doc.add_table(rows=5, cols=4)
    mkt_widths = [Inches(1.8), Inches(1.2), Inches(1.6), Inches(2.3)]
    mkt_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT]

    mkt_headers = ["Sector Sub-Segment", "Market Leader", "Top Player Share Breakdown", "Tencent Strategic Positioning"]
    for i, text in enumerate(mkt_headers):
        mkt_table.rows[0].cells[i].paragraphs[0].text = text

    mkt_data = [
        ["China Mobile Gaming", "Tencent", "Tencent (~42%), NetEase (~16%), Mihoyo (~9%)",
         "Dominant publishing & evergreen IP engine"],
        ["China Digital Advertising", "ByteDance", "ByteDance (~26%), Alibaba (~19%), Tencent (~16%)",
         "Fastest growing ad inventory (Video Accounts)"],
        ["Mainland China Cloud Infra", "Alibaba Cloud", "Alibaba (36%), Huawei (16%), Tencent (9%)",
         "Pivoting from IaaS volume to PaaS AI models"],
        ["Mobile Payments (Commercial)", "Duopoly", "Alipay (~49%), WeChat Pay (~44%)",
         "Ubiquitous high-frequency merchant network"]
    ]
    for r_idx, row_data in enumerate(mkt_data, start=1):
        for c_idx, val in enumerate(row_data):
            mkt_table.rows[r_idx].cells[c_idx].paragraphs[0].text = val

    format_table(mkt_table, mkt_widths, mkt_aligns)
    add_p(doc, "", space_before=4, space_after=4)

    # ---------------------------------------------------------
    # MODULE 3
    # ---------------------------------------------------------
    add_h1(doc, "3. Corporate Biography & Governance")
    add_h2(doc, "Chronological Narrative Biography")
    add_p(doc,
          "Tencent was founded in November 1998 in Shenzhen by Ma Huateng (Pony Ma) and his Shenzhen University classmates. The enterprise initially struggled to monetize its PC messaging tool OICQ (later QQ), facing bankruptcy from runaway bandwidth costs. This capital crisis forged Tencent's foundational culture—'Benfen' (product perfectionism and operational endurance)—leading to direct consumer monetization via virtual avatars ('QQ Show') and Q Coins.")
    add_p(doc,
          "Tencent listed on the Hong Kong Stock Exchange in June 2004 (HKEX: 0700) at HKD 3.70 per share. Following the intense desktop competition of the '3Q War' in 2010, Pony Ma executed a transformative strategic pivot toward ecosystem open-platform architecture and mobile messaging. In January 2011, Allen Zhang's team launched Weixin (WeChat), which evolved from messaging into China's default mobile operating system. Concurrently, Tencent adopted an investment platform strategy, acquiring non-controlling stakes in category specialists like JD.com, Meituan, and Pinduoduo while retaining direct gaming IP control through acquisitions of Riot Games and Supercell.")
    add_p(doc,
          "In recent years, following domestic technology regulatory realignments between 2020 and 2022, Tencent demonstrated capital allocation discipline by distributing over $36 billion in public equity holdings (JD.com and Meituan) directly to shareholders as special dividends. Today, Tencent operates as a highly disciplined cash-generative platform, channeling operating cash flows into AI infrastructure (Hunyuan LLM), WeChat Channels commercialization, global game publishing, and large-scale open-market share repurchases.")

    add_h2(doc, "Governance Structure & Alignment Matrix")
    gov_table = doc.add_table(rows=4, cols=4)
    gov_widths = [Inches(2.0), Inches(1.2), Inches(1.4), Inches(2.3)]
    gov_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT]

    gov_headers = ["Shareholder / Executive", "Equity Stake (%)", "Holding Vehicle",
                   "Alignment & Compensation Structure"]
    for i, text in enumerate(gov_headers):
        gov_table.rows[0].cells[i].paragraphs[0].text = text

    gov_data = [
        ["Prosus N.V. / Naspers", "22.99%", "MIH Internet Holdings B.V.",
         "Long-term strategic backer; orderly buyback reduction"],
        ["Ma Huateng (Pony Ma)", "7.91%", "Advance Data Services / Direct",
         "Chairman & CEO; multi-billion dollar skin in the game"],
        ["Public / Southbound Connect", "69.10%", "Global Institutional Float",
         "Broad institutional backing (BlackRock, Vanguard)"]
    ]
    for r_idx, row_data in enumerate(gov_data, start=1):
        for c_idx, val in enumerate(row_data):
            gov_table.rows[r_idx].cells[c_idx].paragraphs[0].text = val

    format_table(gov_table, gov_widths, gov_aligns)
    add_p(doc, "", space_before=4, space_after=4)

    # ---------------------------------------------------------
    # MODULE 4
    # ---------------------------------------------------------
    add_h1(doc, "4. Balance Sheet Fortitude & Financial Leverage")
    add_p(doc,
          "Comprehensive Financial Debt Rule Applied: Total Debt = Short-Term Debt + Long-Term Debt + Capitalized Right-of-Use Lease Liabilities (IFRS 16 / ASC 842).")

    add_h2(doc, "Core Solvency Ledger")
    solv_table = doc.add_table(rows=8, cols=5)
    solv_widths = [Inches(2.5), Inches(1.1), Inches(1.1), Inches(1.1), Inches(1.1)]
    solv_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                   WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT]

    solv_headers = ["Core Solvency Metric (RMB M)", "FY2023", "FY2024", "FY2025", "3-Yr Trend"]
    for i, text in enumerate(solv_headers):
        solv_table.rows[0].cells[i].paragraphs[0].text = text

    solv_data = [
        ["Short-Term Debt & Current Portion", "41,568", "44,210", "48,125", "+15.8%"],
        ["Long-Term Debt (Bonds/Notes/Loans)", "293,425", "301,650", "318,450", "+8.5%"],
        ["Capitalized Lease Liabilities", "19,850", "20,410", "20,225", "+1.9%"],
        ["Total Comprehensive Financial Debt", "354,843", "366,270", "386,800", "+9.0%"],
        ["(-) Cash & Short-Term Investments", "(402,800)", "(415,600)", "(494,900)", "+22.9%"],
        ["Net Financial Debt (Net Cash)", "(47,957)", "(49,330)", "(108,100)", "+125.4%"],
        ["Total Shareholder Equity", "891,250", "1,028,400", "1,211,627", "+36.0%"]
    ]
    for r_idx, row_data in enumerate(solv_data, start=1):
        for c_idx, val in enumerate(row_data):
            solv_table.rows[r_idx].cells[c_idx].paragraphs[0].text = val

    format_table(solv_table, solv_widths, solv_aligns)
    add_p(doc, "", space_before=4, space_after=4)

    add_h2(doc, "Solvency Targets & Credit Horizons")
    target_table = doc.add_table(rows=4, cols=5)
    target_widths = [Inches(2.5), Inches(1.1), Inches(1.1), Inches(1.1), Inches(1.1)]
    target_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                     WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.CENTER]

    tgt_headers = ["Leverage & Solvency Metric", "FY2023", "FY2024", "FY2025", "Credit Status"]
    for i, text in enumerate(tgt_headers):
        target_table.rows[0].cells[i].paragraphs[0].text = text

    tgt_data = [
        ["Total Debt / Equity (D/E)", "0.398x", "0.356x", "0.319x", "PASSED"],
        ["Operating Cash Flow (OCF Baseline)", "221,962", "240,180", "278,250", "PASSED"],
        ["Debt Clearance Horizon (Total Debt / OCF)", "1.60x", "1.52x", "1.39x", "PASSED"]
    ]
    for r_idx, row_data in enumerate(tgt_data, start=1):
        for c_idx, val in enumerate(row_data):
            target_table.rows[r_idx].cells[c_idx].paragraphs[0].text = val

    format_table(target_table, target_widths, target_aligns)
    add_p(doc, "", space_before=4, space_after=4)

    add_h2(doc, "3-Step DuPont Decomposition Vector")
    dup_table = doc.add_table(rows=5, cols=5)
    dup_widths = [Inches(2.5), Inches(1.1), Inches(1.1), Inches(1.1), Inches(1.1)]
    dup_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                  WD_ALIGN_PARAGRAPH.RIGHT]

    dup_headers = ["DuPont Return Layer", "FY2023", "FY2024", "FY2025", "Diagnostic Trend"]
    for i, text in enumerate(dup_headers):
        dup_table.rows[0].cells[i].paragraphs[0].text = text

    dup_data = [
        ["(1) Net Profit Margin (%)", "19.38%", "29.75%", "30.57%", "+1,119 bps"],
        ["(2) Asset Turnover Ratio (x)", "0.387x", "0.389x", "0.366x", "Stable Velocity"],
        ["(3) Equity Multiplier (x)", "1.765x", "1.651x", "1.693x", "De-leveraging"],
        ["(=) Return on Equity (ROE %)", "13.25%", "19.10%", "18.94%", "Margin Driven"]
    ]
    for r_idx, row_data in enumerate(dup_data, start=1):
        for c_idx, val in enumerate(row_data):
            dup_table.rows[r_idx].cells[c_idx].paragraphs[0].text = val

    format_table(dup_table, dup_widths, dup_aligns)
    add_p(doc, "", space_before=4, space_after=4)

    add_h2(doc, "Asset Substance & Impairment Risks")
    add_p(doc,
          "Goodwill and Net Intangibles represent 9.72% of Total Assets in FY2025 (RMB 199.3B combined vs RMB 2,051.4B Total Assets), declining from 13.90% in FY2023. Tangible Book Value Equity Core stands at RMB 1,012.3B (83.55% of total book equity), providing strong tangible balance sheet backing and minimal impairment risk.")

    # ---------------------------------------------------------
    # MODULE 5
    # ---------------------------------------------------------
    add_h1(doc, "5. Earnings Quality & Cash Flow Physics")
    add_h2(doc, "Revenue-to-Cash Conversion Ledger")

    eq_table = doc.add_table(rows=6, cols=5)
    eq_widths = [Inches(2.5), Inches(1.1), Inches(1.1), Inches(1.1), Inches(1.1)]
    eq_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                 WD_ALIGN_PARAGRAPH.RIGHT]

    eq_headers = ["Cash Generation Metric (RMB M)", "FY2023", "FY2024", "FY2025", "3-Yr Average"]
    for i, text in enumerate(eq_headers):
        eq_table.rows[0].cells[i].paragraphs[0].text = text

    eq_data = [
        ["Net Income", "118,048", "195,755", "229,825", "181,209"],
        ["(+) Depreciation & Amortization", "38,200", "39,500", "41,200", "39,633"],
        ["(-) Estimated Maintenance CapEx", "(8,358)", "(11,340)", "(16,975)", "(12,224)"],
        ["(=) Owner's Earnings (OE)", "147,890", "223,915", "254,050", "208,618"],
        ["OE / Net Income Conversion Ratio", "1.25x", "1.14x", "1.11x", "1.15x"]
    ]
    for r_idx, row_data in enumerate(eq_data, start=1):
        for c_idx, val in enumerate(row_data):
            eq_table.rows[r_idx].cells[c_idx].paragraphs[0].text = val

    format_table(eq_table, eq_widths, eq_aligns)
    add_p(doc, "", space_before=4, space_after=4)

    add_h2(doc, "Capital Intensity & Operational Velocity Matrix")
    cap_table = doc.add_table(rows=5, cols=5)
    cap_widths = [Inches(2.5), Inches(1.1), Inches(1.1), Inches(1.1), Inches(1.1)]
    cap_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                  WD_ALIGN_PARAGRAPH.RIGHT]

    cap_headers = ["Efficiency Metric", "FY2023", "FY2024", "FY2025", "Core Diagnostic"]
    for i, text in enumerate(cap_headers):
        cap_table.rows[0].cells[i].paragraphs[0].text = text

    cap_data = [
        ["Gross Profit Margin (%)", "48.17%", "52.88%", "53.40%", "5Y Std Dev (σ): 4.84%"],
        ["Capital Intensity (CapEx / OCF)", "10.76%", "13.49%", "17.43%", "3Y Avg: 14.15% (Light)"],
        ["Cash Conversion Cycle (CCC Days)", "-52 Days", "-55 Days", "-58 Days", "Negative CCC Provider"],
        ["CCC Breakdown (DIO + DSO - DPO)", "0 + 32 - 84", "0 + 31 - 86", "0 + 30 - 88", "Suppliers Fund Ops"]
    ]
    for r_idx, row_data in enumerate(cap_data, start=1):
        for c_idx, val in enumerate(row_data):
            cap_table.rows[r_idx].cells[c_idx].paragraphs[0].text = val

    format_table(cap_table, cap_widths, cap_aligns)
    add_p(doc, "", space_before=4, space_after=4)

    # ---------------------------------------------------------
    # MODULE 6
    # ---------------------------------------------------------
    add_h1(doc, "6. Strategic Franchise Moat & Longevity")
    add_h2(doc, "Structural Defense Matrix")

    moat_table = doc.add_table(rows=5, cols=3)
    moat_widths = [Inches(2.2), Inches(0.8), Inches(3.9)]
    moat_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT]

    m_headers = ["Pillar Vector", "Score", "Strategic Evidence Evaluation"]
    for i, text in enumerate(m_headers):
        moat_table.rows[0].cells[i].paragraphs[0].text = text

    m_data = [
        ["Customer Lock-In & Switching Costs", "5 / 5",
         "Weixin social graph creates near-infinite switching costs across 1.4B accounts."],
        ["Unit Economic Scale Protections", "5 / 5",
         "Zero-CAC traffic routing provides an unbeatable distribution cost advantage."],
        ["CAP Longevity", "4 / 5", "Decadal moat expanding via WeChat Video Accounts and global gaming IP."],
        ["Antifragile Resilience", "4 / 5",
         "Net cash balance sheet absorbs regulatory shifts and technological pivots."]
    ]
    for r_idx, row_data in enumerate(m_data, start=1):
        for c_idx, val in enumerate(row_data):
            moat_table.rows[r_idx].cells[c_idx].paragraphs[0].text = val

    format_table(moat_table, moat_widths, moat_aligns)
    add_p(doc, "", space_before=4, space_after=4)

    add_h2(doc, "Quality Score & Asset Categorization")
    add_p(doc, "• Total Pillar Score: 18 / 20", bold=True)
    add_p(doc, "• Quality Score Formula: (18 / 20) * 100% = 90.0%", bold=True)
    add_p(doc, "• Asset Categorization: GREAT (Score >= 80.0%)", bold=True, color_rgb=(16, 44, 87))

    add_h2(doc, "The 10-Year Terminal Failure Vector ('The Kill Shot')")
    add_p(doc,
          "Existential Degradation Catalyst: Disintermediation of the Native Social Operating System via AI-Native Spatial or Conversational Interfaces (Structural Vulnerability Score: 2/5). If the primary human-computer interaction model shifts away from mobile screen taps toward hardware-agnostic multimodal AI agents that directly execute user intent, Weixin could lose its status as the default digital gatekeeper, compressing platform take-rates and advertising yields.")

    # ---------------------------------------------------------
    # MODULE 7
    # ---------------------------------------------------------
    add_h1(doc, "7. Intrinsic Valuation & Action Price Matrix")
    add_h2(doc, "Quality-to-Penalty Translation Audit")
    add_p(doc, "• Max MoS Penalty Cap = 20.0%")
    add_p(doc, "• MoS Penalty Premium Formula: (1 - Quality_Score) * 20.0%")
    add_p(doc, "• Calculated Premium: (1 - 0.9000) * 20.0% = 2.00% MoS Penalty Premium")

    add_h2(doc, "First-Principles Valuation Inputs")
    val_table = doc.add_table(rows=6, cols=3)
    val_widths = [Inches(2.5), Inches(1.8), Inches(2.6)]
    val_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]

    v_headers = ["Valuation Parameter", "Input Value", "Unit / Methodology Notes"]
    for i, text in enumerate(v_headers):
        val_table.rows[0].cells[i].paragraphs[0].text = text

    v_data = [
        ["Baseline Owner's Earnings (OE_0)", "RMB 209,280.00 M", "FY2025 Attributable Owner's Cash Flow"],
        ["Net Cash Per Share", "12.97 HKD", "Adjusted Net Cash per share in Market Currency"],
        ["Sustainable OE Growth Rate (g)", "10.5%", "3-Year CAGR baseline"],
        ["Investment Horizon (n)", "3 Years", "Standard research compounding period"],
        ["Terminal Yield Hurdle (Y_target)", "10.0%", "10x EV/OE Terminal Exit Multiple"]
    ]
    for r_idx, row_data in enumerate(v_data, start=1):
        for c_idx, val in enumerate(row_data):
            val_table.rows[r_idx].cells[c_idx].paragraphs[0].text = val

    format_table(val_table, val_widths, val_aligns)
    add_p(doc, "", space_before=4, space_after=4)

    add_h2(doc, "First-Principles Value Bridge")
    add_p(doc,
          "Year 3 OE_3 = 209,280.00 * (1 + 0.105)^3 = RMB 282,367.40 Million (HKD 324,722.51 Million or 35.22 HKD/share).")
    add_p(doc, "Terminal EV_3 = 35.22 / 0.10 = 352.19 HKD per share.")
    add_p(doc, "Year-3 Expected Equity Value = 352.19 + 12.97 = 365.16 HKD per share.")

    add_h2(doc, "Buy-Side Action Price Matrix")
    act_table = doc.add_table(rows=6, cols=7)
    act_widths = [Inches(1.2), Inches(0.8), Inches(0.8), Inches(0.8), Inches(1.0), Inches(1.1), Inches(1.2)]
    act_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                  WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.CENTER]

    a_headers = ["Action Signal", "Base Hurdle", "MoS Penalty", "Adjusted", "Price Target", "MoS Spread", "Action"]
    for i, text in enumerate(a_headers):
        act_table.rows[0].cells[i].paragraphs[0].text = text

    a_data = [
        ["Strong Buy", "30.0%", "+2.0%", "32.0%", "158.77 HKD", "-59.3%", "Wait"],
        ["Standard Entry", "20.0%", "+2.0%", "22.0%", "201.10 HKD", "-48.4%", "Wait"],
        ["Current Price", "N/A", "N/A", "-2.2% IRR", "390.00 HKD", "0.0%", "HOLD / HARVEST"],
        ["Standard Exit", "4.0%", "+2.0%", "6.0%", "306.60 HKD", "-21.4%", "Hold / Trim"],
        ["Strong Sell", "0.0%", "+2.0%", "2.0%", "344.10 HKD", "-11.8%", "Hold / Trim"]
    ]
    for r_idx, row_data in enumerate(a_data, start=1):
        for c_idx, val in enumerate(row_data):
            act_table.rows[r_idx].cells[c_idx].paragraphs[0].text = val

    format_table(act_table, act_widths, act_aligns)
    add_p(doc, "", space_before=4, space_after=6)

    # Final Verdict Summary
    add_callout_box(
        doc,
        "RECOMMENDATION: HOLD / HARVEST. Tencent is an exceptionally high-quality business trading at a modest premium to its 3-year value bridge (365.16 HKD expected equity value). Existing investors should hold positions to compound owner earnings, while new capital allocations should await pullbacks toward the 201.10 HKD standard entry target.",
        bold_prefix="PORTFOLIO ALLOCATION VERDICT: "
    )

    # Save Document
    doc.save(output_filename)
    print(f"Report successfully generated and saved as '{output_filename}'.")


if __name__ == '__main__':
    build_report()