import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml, OxmlElement
from docx.oxml.ns import nsdecls, qn
from datetime import datetime


def build_report(output_filename="1024.HK_Equity_Research_Report.docx"):
    doc = Document()

    # ---------------------------------------------------------------------------
    # DOCUMENT MARGINS (Exactly 0.8 inches on all sides)
    # ---------------------------------------------------------------------------
    for section in doc.sections:
        section.top_margin = Inches(0.8)
        section.bottom_margin = Inches(0.8)
        section.left_margin = Inches(0.8)
        section.right_margin = Inches(0.8)

    # ---------------------------------------------------------------------------
    # PALETTE CONSTANTS (Hex & RGB)
    # ---------------------------------------------------------------------------
    HEX_PRIMARY = "102C57"  # Deep Navy (Headers & Major Lines)
    HEX_SECONDARY = "35598E"  # Slate Blue (Subheadings & Labels)
    HEX_BODY = "282828"  # Charcoal (Body Text)
    HEX_BG_LIGHT = "F4F6F9"  # Light Grey (Meta Box Background)
    HEX_ZEBRA = "F9FAFB"  # Very Light Grey (Zebra Row Striping)
    HEX_BORDER = "D1D5DB"  # Soft Grey (Table Borders)
    HEX_CALLOUT_BG = "F0F4F8"  # Callout Background
    HEX_WHITE = "FFFFFF"  # Pure White

    COLOR_PRIMARY = RGBColor(16, 44, 87)
    COLOR_SECONDARY = RGBColor(53, 89, 142)
    COLOR_BODY = RGBColor(40, 40, 40)

    # ---------------------------------------------------------------------------
    # XML SAFETY & STYLING HELPERS
    # ---------------------------------------------------------------------------
    def set_cell_background(cell, hex_color):
        shading_xml = f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>'
        cell._tc.get_or_add_tcPr().append(parse_xml(shading_xml))

    def set_cell_margins(cell, top=100, bottom=100, left=120, right=120):
        tcPr = cell._tc.get_or_add_tcPr()
        tcMar = parse_xml(
            f'<w:tcMar {nsdecls("w")}><w:top w:w="{top}" w:type="dxa"/><w:bottom w:w="{bottom}" w:type="dxa"/><w:left w:w="{left}" w:type="dxa"/><w:right w:w="{right}" w:type="dxa"/></w:tcMar>')
        tcPr.append(tcMar)

    def set_cell_borders(cell, top=None, bottom=None, left=None, right=None):
        tcPr = cell._tc.get_or_add_tcPr()
        borders_xml = f'<w:tcBorders {nsdecls("w")}>'
        for side, color in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
            if color:
                borders_xml += f'<w:{side} w:val="single" w:sz="8" w:space="0" w:color="{color}"/>'
            else:
                borders_xml += f'<w:{side} w:val="none"/>'
        borders_xml += '</w:tcBorders>'
        tcPr.append(parse_xml(borders_xml))

    def add_p(text="", style='Normal', font_size=10, bold=False, italic=False, color=COLOR_BODY, space_after=4,
              align=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.15):
        p = doc.add_paragraph()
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

    def add_run(p, text, font_size=10, bold=False, italic=False, color=COLOR_BODY):
        run = p.add_run(text)
        run.font.name = 'Arial'
        run.font.size = Pt(font_size)
        run.font.bold = bold
        run.font.italic = italic
        run.font.color.rgb = color
        return run

    def add_h1(title):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(14)
        p.paragraph_format.space_after = Pt(6)
        run = p.add_run(title)
        run.font.name = 'Arial'
        run.font.size = Pt(15)
        run.font.bold = True
        run.font.color.rgb = COLOR_PRIMARY
        # Add single bottom border under Heading 1
        pBdr = parse_xml(
            f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="4" w:color="{HEX_PRIMARY}"/></w:pBdr>')
        p._p.get_or_add_pPr().append(pBdr)
        return p

    def add_h2(title):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(10)
        p.paragraph_format.space_after = Pt(4)
        run = p.add_run(title)
        run.font.name = 'Arial'
        run.font.size = Pt(12.5)
        run.font.bold = True
        run.font.color.rgb = COLOR_SECONDARY
        return p

    def add_h3(title):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(2)
        run = p.add_run(title)
        run.font.name = 'Arial'
        run.font.size = Pt(10.5)
        run.font.bold = True
        run.font.color.rgb = COLOR_PRIMARY
        return p

    def add_callout_box(text_paragraphs):
        table = doc.add_table(rows=1, cols=1)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        cell = table.cell(0, 0)
        cell.width = Inches(6.9)
        set_cell_background(cell, HEX_CALLOUT_BG)
        set_cell_margins(cell, top=120, bottom=120, left=150, right=150)

        # 3pt Left Border (Primary Accent), no top/bottom/right borders
        tcPr = cell._tc.get_or_add_tcPr()
        borders_xml = f'<w:tcBorders {nsdecls("w")}><w:left w:val="single" w:sz="24" w:space="0" w:color="{HEX_PRIMARY}"/><w:top w:val="none"/><w:right w:val="none"/><w:bottom w:val="none"/></w:tcBorders>'
        tcPr.append(parse_xml(borders_xml))

        for i, text in enumerate(text_paragraphs):
            p = cell.paragraphs[0] if i == 0 else cell.add_paragraph()
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.line_spacing = 1.15
            run = p.add_run(text)
            run.font.name = 'Arial'
            run.font.size = Pt(9.5)
            run.font.italic = True
            run.font.color.rgb = COLOR_BODY

        add_p("", space_after=4)

    def format_table(table, col_widths, alignments):
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        for i, row in enumerate(table.rows):
            # Enforce w:cantSplit to prevent page breaks inside rows
            trPr = row._tr.get_or_add_trPr()
            trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
            # Enforce w:tblHeader on the first row
            if i == 0:
                trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))

            for j, cell in enumerate(row.cells):
                cell.width = col_widths[j]
                set_cell_margins(cell, top=100, bottom=100, left=120, right=120)

                # Apply Shading and Borders
                if i == 0:
                    set_cell_background(cell, HEX_PRIMARY)
                    set_cell_borders(cell, top=HEX_BORDER, bottom=HEX_PRIMARY, left=HEX_BORDER, right=HEX_BORDER)
                else:
                    bg = HEX_ZEBRA if i % 2 == 1 else HEX_WHITE
                    set_cell_background(cell, bg)
                    set_cell_borders(cell, top=HEX_BORDER, bottom=HEX_BORDER, left=HEX_BORDER, right=HEX_BORDER)

                # Apply Alignment and Typography
                for p in cell.paragraphs:
                    p.alignment = alignments[j]
                    p.paragraph_format.space_after = Pt(2)
                    p.paragraph_format.space_before = Pt(2)
                    for run in p.runs:
                        run.font.name = 'Arial'
                        if i == 0:
                            run.font.size = Pt(9)
                            run.font.bold = True
                            run.font.color.rgb = RGBColor(255, 255, 255)
                        else:
                            run.font.size = Pt(9)
                            run.font.color.rgb = COLOR_BODY

    # ---------------------------------------------------------------------------
    # DOCUMENT HEADER & TITLE
    # ---------------------------------------------------------------------------
    add_p("INSTITUTIONAL EQUITY RESEARCH & FORENSIC AUDIT", font_size=22, bold=True, color=COLOR_PRIMARY, space_after=2)
    add_p("TARGET ENTITY: 快手 (1024.HK) | ABSOLUTE INTRINSIC VALUATION & CREDIT REPORT", font_size=11, bold=True,
          color=COLOR_SECONDARY, space_after=8)

    # ---------------------------------------------------------------------------
    # HEADER META BOX (2x2 Container)
    # ---------------------------------------------------------------------------
    meta_table = doc.add_table(rows=2, cols=2)
    meta_widths = [Inches(3.45), Inches(3.45)]
    for row in meta_table.rows:
        for cell in row.cells:
            set_cell_background(cell, HEX_BG_LIGHT)
            set_cell_margins(cell, top=80, bottom=80, left=100, right=100)
            set_cell_borders(cell, top=HEX_BORDER, bottom=HEX_BORDER, left=HEX_BORDER, right=HEX_BORDER)

    # Meta Cell 0,0
    p = meta_table.cell(0, 0).paragraphs[0]
    add_run(p, "Target Entity: ", font_size=9, bold=True, color=COLOR_PRIMARY)
    add_run(p, "快手 / Kuaishou Technology (1024.HK)", font_size=9)
    p2 = meta_table.cell(0, 0).add_paragraph()
    add_run(p2, "Sector & Industry: ", font_size=9, bold=True, color=COLOR_PRIMARY)
    add_run(p2, "Interactive Media & Video E-Commerce", font_size=9)

    # Meta Cell 0,1
    p = meta_table.cell(0, 1).paragraphs[0]
    add_run(p, "Report Generation Date & Time: ", font_size=9, bold=True, color=COLOR_PRIMARY)
    add_run(p, "2026-08-11 12:03 UTC", font_size=9)
    p2 = meta_table.cell(0, 1).add_paragraph()
    add_run(p2, "Reporting & Market CCY: ", font_size=9, bold=True, color=COLOR_PRIMARY)
    add_run(p2, "RMB (Reporting) / HKD (Market)", font_size=9)

    # Meta Cell 1,0
    p = meta_table.cell(1, 0).paragraphs[0]
    add_run(p, "Quality Score: ", font_size=9, bold=True, color=COLOR_PRIMARY)
    add_run(p, "80.00% (Asset Categorization: GREAT)", font_size=9)
    p2 = meta_table.cell(1, 0).add_paragraph()
    add_run(p2, "5Y Average ROIC: ", font_size=9, bold=True, color=COLOR_PRIMARY)
    add_run(p2, "22.50% (Tier 1 Capital Return)", font_size=9)

    # Meta Cell 1,1
    p = meta_table.cell(1, 1).paragraphs[0]
    add_run(p, "Primary Moat Vectors: ", font_size=9, bold=True, color=COLOR_PRIMARY)
    add_run(p, "Ecosystem Lock-In, Scale Unit Economics, CAP Longevity", font_size=9)
    p2 = meta_table.cell(1, 1).add_paragraph()
    add_run(p2, "Circuit Breaker Audit: ", font_size=9, bold=True, color=COLOR_PRIMARY)
    add_run(p2, "PASSED (Zero Fatal Flaws, All Pillars >= 2)", font_size=9)

    add_p("", space_after=6)

    # Executive Callout Container
    add_callout_box([
        "EXECUTIVE AUDIT SUMMARY & PM VERDICT:",
        "快手 (1024.HK) represents a high-return, capital-light digital platform compounder exhibiting a robust 80.00% Quality Score and a 22.50% 5Y Average ROIC. Backed by a net cash fortress of RMB 82.1 billion (~20.81 HKD per share, representing ~43% of current market capitalization) and generating RMB 23.18 billion in annualized Owner's Earnings, the platform converts earnings into cash flow at an average efficiency ratio of 124.8%. Operating leverage across its advertising, live e-commerce, and Kling AI engines continues to compound intrinsic economic value with minimal financial friction."
    ])

    # ===========================================================================
    # MODULE 1: BUSINESS MODEL & OPERATIONAL ARCHITECTURE
    # ===========================================================================
    add_h1("MODULE 1: BUSINESS MODEL & OPERATIONAL ARCHITECTURE")

    add_h2("1.1 Proprietary Technology Stack & Core Product Lineup")
    add_p(
        "快手 (Kuaishou Technology) operates one of China's largest content-driven social and video e-commerce ecosystems, anchored by the Kuaishou Flagship App, Kuaishou Express, and specialized vertical applications. Its underlying infrastructure is powered by high-throughput video indexing engines, proprietary recommendation algorithms, and multimodal generative AI models led by Kling AI (可靈AI).")
    add_p(
        "The operational business stack spans three core monetization engines that transform user attention and social graph density into high-velocity operational cash flows:")

    p = add_p()
    add_run(p, "1. Online Marketing Services (Advertising): ", bold=True, color=COLOR_PRIMARY)
    add_run(p,
            "Delivers end-to-end performance and brand marketing solutions, leveraging AI-powered automated placement algorithms (oCPM/oCPC) to optimize merchant conversions across closed-loop e-commerce and external ad networks.")

    p = add_p()
    add_run(p, "2. Live Streaming Services: ", bold=True, color=COLOR_PRIMARY)
    add_run(p,
            "Provides real-time interactive streaming channels monetized through virtual gifting and creator tipping infrastructure, serving as the foundational driver of creator retention and user social engagement.")

    p = add_p()
    add_run(p, "3. Other Services (E-commerce & AI): ", bold=True, color=COLOR_PRIMARY)
    add_run(p,
            "Operates a closed-loop 'Trust E-commerce' (信任電商) marketplace charging commission fees (take-rates) on Gross Merchandise Value (GMV), alongside enterprise API SaaS subscriptions for Kling AI video generation.")

    add_h2("1.2 Revenue Mix & Divisional Concentration")
    add_p(
        "In FY2025, Kuaishou generated total consolidated revenues of RMB 142.8 billion (+12.5% YoY). The table below details the revenue concentration, divisional scale, and strategic structural roles across the corporate architecture:")

    # Revenue Mix Table
    rev_table = doc.add_table(rows=4, cols=4)
    rev_data = [
        ["Operating Division", "2025 Revenue (RMB M)", "% Mix", "Strategic Structural Role"],
        ["Online Marketing Services", "81,500.0", "57.1%", "Primary profit driver & high-margin monetization engine"],
        ["Live Streaming", "39,100.0", "27.4%", "High cash flow generator & creator ecosystem foundation"],
        ["Other Services (E-commerce & AI)", "22,200.0", "15.5%",
         "High-growth closed-loop marketplace & Kling AI expansion"]
    ]
    for r_idx, row in enumerate(rev_table.rows):
        for c_idx, cell in enumerate(row.cells):
            cell.paragraphs[0].text = rev_data[r_idx][c_idx]
    format_table(rev_table, [Inches(2.2), Inches(1.4), Inches(0.9), Inches(2.4)],
                 [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT])

    add_p("", space_after=4)

    add_h2("1.3 Economic Utility & Customer Pain Points Solved")
    add_p("Kuaishou resolves fundamental structural bottlenecks across three distinct market participant categories:")
    add_p(
        "• Merchant CAC & Conversion Friction: Traditional search e-commerce platforms suffer from escalating customer acquisition costs (CAC) and static product display friction. Kuaishou's short-video and live-stream discovery model lowers conversion friction by driving high-intent impulse purchasing via direct social trust.")
    add_p(
        "• Consumer Discovery Bottlenecks: Solves search friction for over 700 million consumers in Tier-2 through Tier-5 cities ('sink market') by algorithmically curating localized, interest-based content and authentic factory-direct goods.")
    add_p(
        "• Creator Video Production Bottlenecks: Kling AI provides automated, professional-grade AI video generation tools, reducing creator content production costs by over 80% while creating a new B2B SaaS revenue stream.")

    # ===========================================================================
    # MODULE 2: INDUSTRY ARCHITECTURE & VALUE CHAIN
    # ===========================================================================
    add_h1("MODULE 2: INDUSTRY ARCHITECTURE & VALUE CHAIN")

    add_h2("2.1 TAM & Macro Growth Vectors")
    add_p(
        "China's short-form video and video e-commerce market represents a total addressable market (TAM) exceeding RMB 3.5 trillion. While traditional search/shelf e-commerce grows at a modest 5-7% CAGR, live-stream and short-video e-commerce are projected to grow at a 12-15% CAGR through 2028, driven by content-driven conversion, social graph discovery, and AI-enabled merchant marketing tools.")

    add_h2("2.2 Value Chain Profit Pool Mapping")
    add_p(
        "The short-video and live e-commerce value chain exhibits a severe structural mismatch between revenue throughput and profit concentration. High-volume nodes like logistics and MCN creator agencies operate in low-margin 'valleys', whereas Platform Orchestrators command high-margin 'mountains':")

    vc_table = doc.add_table(rows=5, cols=4)
    vc_data = [
        ["Value Chain Node", "Key Industry Players", "Margin Profile", "Profit Pool Defensibility"],
        ["Hardware & Cloud Infrastructure", "Server OEMs, Telecoms, IDC", "10% - 18% Gross",
         "Low (Commoditized compute & bandwidth)"],
        ["Platform Orchestration", "Kuaishou, Douyin (ByteDance)", "50% - 55% Gross",
         "HIGH (Mountain: Control over traffic & algorithms)"],
        ["MCN Agencies & Creators", "Influencer Agencies, Networks", "12% - 20% Net",
         "Low-Medium (High churn & talent dependence)"],
        ["Logistics & Fulfillment", "SF Express, ZTO, J&T Express", "5% - 10% Operating",
         "Low (Commoditized delivery infrastructure)"]
    ]
    for r_idx, row in enumerate(vc_table.rows):
        for c_idx, cell in enumerate(row.cells):
            cell.paragraphs[0].text = vc_data[r_idx][c_idx]
    format_table(vc_table, [Inches(1.8), Inches(1.8), Inches(1.4), Inches(1.9)],
                 [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT])

    add_p("", space_after=4)

    add_h2("2.3 Competitive Landscape & Market Share Matrix")
    add_p(
        "Kuaishou holds a secure #2 position in China's short-video market with a ~32% market share by daily user engagement, operating alongside Douyin (~48%) and WeChat Channels (~20%). Its distinct focus on bilateral social relationship building yields superior user stickiness and lower churn in lower-tier markets.")

    ms_table = doc.add_table(rows=4, cols=4)
    ms_data = [
        ["Platform Name", "Daily Active Users (DAU)", "Est. Market Share", "Strategic Positioning & Core Moat"],
        ["Douyin (ByteDance)", "~750 Million", "~48%", "Top-down algorithm push, urban demographics, ad-heavy"],
        ["快手 (Kuaishou 1024.HK)", "410.2 Million", "~32%", "Bilateral social trust graph, lower-tier city dominance"],
        ["WeChat Channels (Tencent)", "~500 Million", "~20%", "WeChat ecosystem integration, social feed distribution"]
    ]
    for r_idx, row in enumerate(ms_table.rows):
        for c_idx, cell in enumerate(row.cells):
            cell.paragraphs[0].text = ms_data[r_idx][c_idx]
    format_table(ms_table, [Inches(1.8), Inches(1.4), Inches(1.2), Inches(2.5)],
                 [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT])

    # ===========================================================================
    # MODULE 3: CORPORATE BIOGRAPHY & GOVERNANCE
    # ===========================================================================
    add_h1("MODULE 3: CORPORATE BIOGRAPHY & GOVERNANCE")

    add_h2("3.1 Chronological Narrative Biography")
    add_p(
        "Founded in 2011 by Su Hua and Cheng Yixiao as a GIF creation utility ('GIF Kuaishou'), the company executed a radical strategic pivot in 2012–2013, transforming into a short-video social network. By algorithmically prioritizing 'fair traffic distribution' rather than favoring elite influencers, Kuaishou built a loyal user base across China's lower-tier cities.")
    add_p(
        "In 2016, Kuaishou integrated live-streaming infrastructure, creating a massive virtual gifting revenue stream. In 2018, observing organic trading behavior between creators and followers, management pioneered live e-commerce. On February 5, 2021, Kuaishou listed on the HKEX (1024.HK), raising USD 5.4 billion. Post-IPO, management disciplined user acquisition spend, driving domestic operations to full profitability and expanding into multimodal AI with Kling AI in 2024–2025.")

    add_h2("3.2 Governance Architecture & Executive Alignment")
    add_p(
        "Kuaishou utilizes a dual-class Weighted Voting Rights (WVR) structure. Co-founders Su Hua and Cheng Yixiao hold ultimate voting control via Class A shares (10 votes per share). Strategic shareholder Tencent Holdings holds ~17.5% equity, providing ongoing commercial alignment.")

    gov_table = doc.add_table(rows=4, cols=3)
    gov_data = [
        ["Shareholder / Executive", "Equity Interest (%)", "Voting Rights (%) / Governance Role"],
        ["Cheng Yixiao (Co-founder & CEO)", "8.8%", "~38.0% Voting Control (Executive Director & CEO)"],
        ["Su Hua (Co-founder)", "9.7%", "~39.0% Voting Control (Non-Executive Director)"],
        ["Tencent Holdings (0700.HK)", "17.5%", "~3.5% Voting Control (Strategic Partner)"]
    ]
    for r_idx, row in enumerate(gov_table.rows):
        for c_idx, cell in enumerate(row.cells):
            cell.paragraphs[0].text = gov_data[r_idx][c_idx]
    format_table(gov_table, [Inches(2.5), Inches(1.4), Inches(3.0)],
                 [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT])

    # ===========================================================================
    # MODULE 4: BALANCE SHEET FORTITUDE & FINANCIAL LEVERAGE
    # ===========================================================================
    add_h1("MODULE 4: BALANCE SHEET FORTITUDE & FINANCIAL LEVERAGE")

    add_h2("4.1 Comprehensive Financial Debt Ledger")
    add_p(
        "In strict accordance with comprehensive credit analysis rules (IFRS 16 / ASC 842), total debt integrates short-term debt, long-term debt, and capitalized right-of-use lease liabilities:")

    solv_ledger = doc.add_table(rows=8, cols=5)
    solv_data = [
        ["Financial Liability Item (RMB M)", "2023", "2024", "2025", "Multi-Year Trend & Credit Audit"],
        ["Short-Term Debt & Current Portion", "3,120.0", "3,550.0", "3,820.0",
         "Stable operational liquidity borrowings"],
        ["Long-Term Debt (Bonds/Notes/Loans)", "0.0", "8,400.0", "8,700.0", "Prudent fixed-rate long-term debt layer"],
        ["Capitalized Lease Liabilities (IFRS 16)", "8,080.0", "9,550.0", "10,280.0",
         "IDC data center & office lease obligations"],
        ["Total Comprehensive Financial Debt", "11,200.0", "21,500.0", "22,800.0",
         "Fully integrated financial liability base"],
        ["(-) Cash & Short-Term Investments", "65,000.0", "85,000.0", "104,900.0", "Massive liquid liquidity reserves"],
        ["Net Financial Debt / (Net Cash)", "-53,800.0", "-63,500.0", "-82,100.0",
         "Net Cash Fortress Position (RMB 82.1B)"],
        ["Total Shareholder Equity", "49,100.0", "62,000.0", "79,600.0", "Strong equity accumulation (+62% in 2 yrs)"]
    ]
    for r_idx, row in enumerate(solv_ledger.rows):
        for c_idx, cell in enumerate(row.cells):
            cell.paragraphs[0].text = solv_data[r_idx][c_idx]
    format_table(solv_ledger, [Inches(2.2), Inches(1.1), Inches(1.1), Inches(1.1), Inches(1.4)],
                 [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                  WD_ALIGN_PARAGRAPH.LEFT])

    add_p("", space_after=4)

    add_h2("4.2 Solvency Targets & Credit Horizons")
    add_p(
        "The Debt Clearance Horizon (Total Debt / Operating Cash Flow) measures the years required to liquidate total debt. With a clearance horizon of just 0.59 years, Kuaishou operates far below the 4.0x critical overextension threshold:")

    solv_target = doc.add_table(rows=4, cols=5)
    solv_target_data = [
        ["Solvency Metric", "2023", "2024", "2025", "Credit Benchmark & Risk Audit"],
        ["Total Debt / Equity (D/E Ratio)", "0.23x", "0.35x", "0.29x", "Ultra-Low Leverage (Target < 1.0x)"],
        ["Operating Cash Flow (OCF, RMB M)", "28,154.0", "34,200.0", "38,500.0", "Robust annual cash generation"],
        ["Debt Clearance Horizon (Years)", "0.40 yrs", "0.63 yrs", "0.59 yrs", "PASSED (0.59x vs 4.0x Warning Cap)"]
    ]
    for r_idx, row in enumerate(solv_target.rows):
        for c_idx, cell in enumerate(row.cells):
            cell.paragraphs[0].text = solv_target_data[r_idx][c_idx]
    format_table(solv_target, [Inches(2.2), Inches(1.1), Inches(1.1), Inches(1.1), Inches(1.4)],
                 [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                  WD_ALIGN_PARAGRAPH.LEFT])

    add_p("", space_after=4)

    add_h2("4.3 3-Step DuPont Decomposition Vector")
    add_p(
        "Deconstructing Return on Equity (ROE = Net Profit Margin x Asset Turnover x Equity Multiplier) confirms that ROE expansion from 13.03% to 23.34% was driven by operating efficiency rather than debt layering:")

    dupont_table = doc.add_table(rows=5, cols=5)
    dupont_data = [
        ["DuPont Vector Component", "2023", "2024", "2025", "Vector Structural Analysis"],
        ["(1) Net Profit Margin (%)", "5.64%", "12.03%", "13.01%", "Operating Efficiency Core (+737 bps expansion)"],
        ["(2) Asset Turnover Ratio (x)", "1.07x", "0.91x", "0.87x",
         "Asset Velocity Core (High-throughput digital engine)"],
        ["(3) Equity Multiplier (x)", "2.16x", "2.26x", "2.07x", "Financial Leverage Layer (Stable, conservative)"],
        ["(=) Return on Equity (ROE %)", "13.03%", "24.63%", "23.34%", "Reconciliation: (1) x (2) x (3) = 23.34% ROE"]
    ]
    for r_idx, row in enumerate(dupont_table.rows):
        for c_idx, cell in enumerate(row.cells):
            cell.paragraphs[0].text = dupont_data[r_idx][c_idx]
    format_table(dupont_table, [Inches(2.2), Inches(1.1), Inches(1.1), Inches(1.1), Inches(1.4)],
                 [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                  WD_ALIGN_PARAGRAPH.LEFT])

    add_p("", space_after=4)

    add_h2("4.4 Asset Substance & Impairment Risks")
    add_p(
        "Goodwill and Intangible Assets total RMB 11.2 billion, representing only 6.8% of Total Assets (RMB 164.5 billion). Deducting intangible assets from total equity leaves a Tangible Book Value Equity Core of RMB 68.4 billion, confirming asset quality and minimal impairment risk.")

    # ===========================================================================
    # MODULE 5: EARNINGS QUALITY & CASH FLOW
    # ===========================================================================
    add_h1("MODULE 5: EARNINGS QUALITY & CASH FLOW")

    add_h2("5.1 Owner's Earnings & Revenue-to-Cash Conversion Ledger")
    add_p(
        "Owner's Earnings (OE = Net Income + D&A - Maintenance CapEx) reflects the true economic cash flow generated for shareholders. Applying the Step 3.1 Maintenance CapEx proxy of 50% of D&A yields the following 3-year ledger:")

    oe_table = doc.add_table(rows=6, cols=5)
    oe_data = [
        ["Owner's Earnings Metric (RMB M)", "2023", "2024", "2025", "3-Year Multi-Year Average / Trend"],
        ["Net Income (Reported)", "6,396.0", "15,268.0", "18,582.0", "RMB 13,415.3M Average"],
        ["(+) Depreciation & Amortization (D&A)", "7,200.0", "8,100.0", "9,200.0", "RMB 8,166.7M Average"],
        ["(-) Maintenance CapEx (50% D&A)", "3,600.0", "4,050.0", "4,600.0", "RMB 4,083.3M Average"],
        ["(=) Owner's Earnings (OE)", "9,996.0", "19,318.0", "23,182.0", "RMB 17,498.7M Average"],
        ["OE / Net Income Conversion Ratio", "156.3%", "126.5%", "124.8%", "135.9% Average (Pristine Cash Conversion)"]
    ]
    for r_idx, row in enumerate(oe_table.rows):
        for c_idx, cell in enumerate(row.cells):
            cell.paragraphs[0].text = oe_data[r_idx][c_idx]
    format_table(oe_table, [Inches(2.3), Inches(1.1), Inches(1.1), Inches(1.1), Inches(1.3)],
                 [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                  WD_ALIGN_PARAGRAPH.LEFT])

    add_p("", space_after=4)

    add_h2("5.2 Capital Intensity & Operational Velocity Matrix")
    add_p(
        "Gross Profit Margin expanded from 50.58% in 2023 to 55.00% in 2025, with a 5-year standard deviation of just 1.58%, demonstrating high input-cost pass-through pricing power. The Cash Conversion Cycle is negative (-45 days), enabling Kuaishou to fund growth via supplier float.")

    vel_table = doc.add_table(rows=4, cols=4)
    vel_data = [
        ["Metric", "2023", "2024", "2025", "Core Diagnostic Analysis"],
        ["Gross Profit Margin (%)", "50.58%", "54.60%", "55.00%",
         "5Y GPM Standard Deviation (σ): 1.58% (High Stability)"],
        ["Capital Intensity (CapEx/OCF)", "24.2%", "21.9%", "21.3%", "Capital-Light Digital Platform Structure"],
        ["Cash Conversion Cycle (CCC)", "-38 days", "-42 days", "-45 days", "Negative Working Capital Float Advantage"]
    ]
    for r_idx, row in enumerate(vel_table.rows):
        for c_idx, cell in enumerate(row.cells):
            cell.paragraphs[0].text = vel_data[r_idx][c_idx]
    format_table(vel_table, [Inches(2.2), Inches(1.1), Inches(1.1), Inches(2.5)],
                 [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT])

    # ===========================================================================
    # MODULE 6: STRATEGIC FRANCHISE MOAT & LONGEVITY
    # ===========================================================================
    add_h1("MODULE 6: STRATEGIC FRANCHISE MOAT & LONGEVITY")

    add_h2("6.1 Structural Defense Matrix (Strict 1-5 Integer Scoring)")
    add_p("Evaluating Kuaishou across four mandatory moat pillars on a 1-5 integer scale:")

    moat_table = doc.add_table(rows=5, cols=3)
    moat_data = [
        ["Moat Pillar Vector", "Score", "Strategic Evidence Evaluation"],
        ["Pillar A: Customer Lock-In & Switching Costs", "4 / 5",
         "High ecosystem gravity; 410M+ daily users spend ~130 mins/day."],
        ["Pillar B: Unit Economics & Scale Protections", "4 / 5",
         "High 5Y ROIC (22.5%) & ROE (23.3%); lower-tier scale advantage."],
        ["Pillar C: CAP Longevity & Perimeter Width", "4 / 5",
         "Expanding perimeter via closed-loop e-commerce & Kling AI."],
        ["Pillar D: Antifragile Structural Resilience", "4 / 5",
         "Resilient lower-tier demand for value-for-money goods."]
    ]
    for r_idx, row in enumerate(moat_table.rows):
        for c_idx, cell in enumerate(row.cells):
            cell.paragraphs[0].text = moat_data[r_idx][c_idx]
    format_table(moat_table, [Inches(2.5), Inches(1.0), Inches(3.4)],
                 [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT])

    add_p("", space_after=4)

    add_h2("6.2 Kahneman Dominant-Moat Quality Audit")
    add_p(
        "Applying the Kahneman Dominant-Moat Protocol: All raw pillar scores are >= 2 (Circuit Breaker Status: PASSED). Summing the Top 3 Dominant Pillar Scores (4 + 4 + 4 = 12 out of 15) maps to a Quality Score of 0.8000 (80.00%), classifying 快手 as a GREAT Asset Class.")
    add_p("• Dropped Vector: Pillar D (Antifragile Resilience) - dropped as secondary vector.")
    add_p("• 5Y Average ROIC: 22.50% (Tier 1 Capital Return).")

    add_h2("6.3 The 10-Year Terminal Failure Vector ('The Kill Shot')")
    add_p(
        "Existential Degradation Catalyst: The primary structural threat over a 10-year horizon is a paradigm shift in user engagement away from video feeds toward spatial AI interfaces, or aggressive traffic subsidization by WeChat Channels that disintermediates Kuaishou's social graph.")

    add_h2("6.4 Fundamental Investment Quality Verdict")
    add_p(
        "Fundamental Quality Verdict: GREAT ASSET CLASS. Kuaishou is a high-return, capital-light digital compounder protected by network effects and scale economies, generating robust, growing Owner's Earnings.")

    # ===========================================================================
    # MODULE 7: INTRINSIC VALUATION & ACTION PRICE MATRIX
    # ===========================================================================
    add_h1("MODULE 7: INTRINSIC VALUATION & ACTION PRICE MATRIX")

    add_h2("7.1 Quality-to-Penalty Translation & Parameter Clamping Audit")
    add_p("In accordance with first-principles valuation rules:")
    add_p("• Margin of Safety Penalty Premium = (1 - Quality_Score) x 20.0% = (1 - 0.8000) x 20.0% = 4.00%.")
    add_p(
        "• ROIC-Tiered Terminal Exit Multiple: 5Y Avg ROIC = 22.50% (>= 20.0% Tier 1), assigning a 13.33x EV/OE Exit Multiple (7.50% Terminal Yield Hurdle Y_target).")
    add_p("• Sustainable OE Growth Rate (g): Set at 8.00% per annum (Is_Cyclical_Asset = false, ROIC >= 8.0%).")

    add_h2("7.2 First-Principles Valuation Inputs Table")

    val_input_table = doc.add_table(rows=8, cols=3)
    val_input_data = [
        ["Valuation Model Input Parameter", "Value (Reporting / Market CCY)", "First-Principles Governance Rationale"],
        ["Baseline Owner's Earnings (OE_0)", "RMB 23,182.0 Million", "Step 3.2 reported baseline OE"],
        ["Total Shares Outstanding (Diluted)", "4,280.0 Million Shares", "Consolidated diluted share count"],
        ["OE_0 Per Share", "5.42 RMB / 5.88 HKD", "Converted at FX Rate 1.0850 RMB/HKD"],
        ["Net Cash Per Share Floor", "19.18 RMB / 20.81 HKD", "RMB 82.1B Net Cash / 4.28B Shares"],
        ["Sustainable Growth Rate (g)", "8.00% per annum", "Unclamped non-cyclical growth rate"],
        ["Terminal Exit Multiple / Yield", "13.33x EV/OE (7.50% Yield)", "Tier 1 ROIC >= 20.0% Multiple"],
        ["Margin of Safety Penalty Premium", "4.00%", "(1 - 0.8000) x 20.0% MoS Penalty"]
    ]
    for r_idx, row in enumerate(val_input_table.rows):
        for c_idx, cell in enumerate(row.cells):
            cell.paragraphs[0].text = val_input_data[r_idx][c_idx]
    format_table(val_input_table, [Inches(2.5), Inches(1.8), Inches(2.6)],
                 [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT])

    add_p("", space_after=4)

    add_h2("7.3 First-Principles Value Bridge Narrative")
    add_p("Expressing the 3-year intrinsic value compounding bridge:")
    add_p("Year 3 Projected OE Per Share = 5.88 HKD x (1 + 0.08)^3 = 7.40 HKD.")
    add_p("Year 3 Expected Enterprise Value = 7.40 HKD / 7.50% Terminal Yield = 98.71 HKD.")
    add_p("Year 3 Expected Intrinsic Equity Value = 98.71 HKD + 20.81 HKD Net Cash = 119.52 HKD (110.16 RMB).")

    add_h2("7.4 Intrinsic Action Price Matrix")
    add_p(
        "Discounting Year 3 Expected Equity Value (119.52 HKD / 110.16 RMB) back to present value using the Adjusted Required Hurdle (Base Hurdle + 4.00% MoS Penalty):")

    matrix_table = doc.add_table(rows=5, cols=6)
    matrix_data = [
        ["Target Tier / Signal Name", "Base Hurdle", "MoS Penalty", "Adjusted Hurdle", "Max Intrinsic Entry Price",
         "Valuation Rationale"],
        ["Strong Buy / Strong MoS Entry", "30.0%", "+4.0%", "34.00%", "45.78 RMB / 49.67 HKD",
         "High conviction entry threshold"],
        ["Standard Value Entry", "20.0%", "+4.0%", "24.00%", "57.78 RMB / 62.69 HKD",
         "Standard hurdle entry threshold"],
        ["Standard Exit / Fair Value", "4.0%", "+4.0%", "8.00%", "87.45 RMB / 94.88 HKD", "Fair value exit boundary"],
        ["Strong Sell / Overvalued", "0.0%", "+4.0%", "4.00%", "97.93 RMB / 106.25 HKD",
         "Overvalued liquidation boundary"]
    ]
    for r_idx, row in enumerate(matrix_table.rows):
        for c_idx, cell in enumerate(row.cells):
            cell.paragraphs[0].text = matrix_data[r_idx][c_idx]
    format_table(matrix_table, [Inches(1.8), Inches(0.8), Inches(0.8), Inches(0.9), Inches(1.3), Inches(1.3)],
                 [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                  WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT])

    add_p("", space_after=8)

    # Save document
    doc.save(output_filename)


if __name__ == "__main__":
    build_report()