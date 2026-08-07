from datetime import datetime
import docx
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Inches, Pt, RGBColor


def set_cell_background(cell, hex_color):
  tcPr = cell._tc.get_or_add_tcPr()
  shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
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


def make_row_header(row):
  trPr = row._tr.get_or_add_trPr()
  tblHeader = parse_xml(f'<w:tblHeader {nsdecls("w")}/>')
  cantSplit = parse_xml(f'<w:cantSplit {nsdecls("w")}/>')
  trPr.append(tblHeader)
  trPr.append(cantSplit)


def make_row_cant_split(row):
  trPr = row._tr.get_or_add_trPr()
  cantSplit = parse_xml(f'<w:cantSplit {nsdecls("w")}/>')
  trPr.append(cantSplit)


def add_p(
    doc,
    text='',
    space_before=0,
    space_after=4,
    line_spacing=1.15,
    bold=False,
    italic=False,
    color_rgb=(40, 40, 40),
    align=WD_ALIGN_PARAGRAPH.LEFT,
):
  p = doc.add_paragraph()
  p.alignment = align
  p.paragraph_format.space_before = Pt(space_before)
  p.paragraph_format.space_after = Pt(space_after)
  p.paragraph_format.line_spacing = line_spacing
  if text:
    run = p.add_run(text)
    run.font.name = 'Arial'
    run.font.size = Pt(10)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = RGBColor(*color_rgb)
  return p


def add_h1(doc, text):
  p = doc.add_paragraph()
  p.paragraph_format.space_before = Pt(16)
  p.paragraph_format.space_after = Pt(6)
  p.paragraph_format.keep_with_next = True
  pPr = p._p.get_or_add_pPr()
  pbdr = parse_xml(
      f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12"'
      ' w:space="4" w:color="102C57"/></w:pBdr>'
  )
  pPr.append(pbdr)
  run = p.add_run(text)
  run.font.name = 'Arial'
  run.font.size = Pt(15)
  run.font.bold = True
  run.font.color.rgb = RGBColor(16, 44, 87)  # Primary Accent: Deep Navy
  return p


def add_h2(doc, text):
  p = doc.add_paragraph()
  p.paragraph_format.space_before = Pt(12)
  p.paragraph_format.space_after = Pt(4)
  p.paragraph_format.keep_with_next = True
  run = p.add_run(text)
  run.font.name = 'Arial'
  run.font.size = Pt(12.5)
  run.font.bold = True
  run.font.color.rgb = RGBColor(53, 89, 142)  # Secondary Accent: Slate Blue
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
  run.font.color.rgb = RGBColor(16, 44, 87)  # Primary Accent
  return p


def add_callout_box(doc, text_list):
  table = doc.add_table(rows=1, cols=1)
  table.alignment = WD_TABLE_ALIGNMENT.CENTER
  table.autofit = False

  cell = table.cell(0, 0)
  cell.width = Inches(6.9)  # 8.5 - 2*0.8
  set_cell_background(cell, 'F0F4F8')  # Callout Background
  set_cell_margins(cell, top=140, bottom=140, left=180, right=180)

  tcPr = cell._tc.get_or_add_tcPr()
  tcBorders = parse_xml(
      f'<w:tcBorders {nsdecls("w")}><w:top w:val="none"/><w:left w:val="single"'
      ' w:sz="24" w:space="0" w:color="102C57"/><w:bottom'
      ' w:val="none"/><w:right w:val="none"/></w:tcBorders>'
  )
  tcPr.append(tcBorders)

  p = cell.paragraphs[0]
  p.paragraph_format.space_after = Pt(4)
  p.paragraph_format.line_spacing = 1.15
  run = p.add_run(text_list[0])
  run.font.name = 'Arial'
  run.font.size = Pt(10)
  run.font.bold = True
  run.font.color.rgb = RGBColor(16, 44, 87)

  for t in text_list[1:]:
    p2 = cell.add_paragraph()
    p2.paragraph_format.space_after = Pt(4)
    p2.paragraph_format.line_spacing = 1.15
    run2 = p2.add_run(t)
    run2.font.name = 'Arial'
    run2.font.size = Pt(9.5)
    run2.font.color.rgb = RGBColor(40, 40, 40)

  doc.add_paragraph().paragraph_format.space_after = Pt(4)


def format_table(
    table, col_widths, col_alignments, header_bg='102C57', border_color='D1D5DB'
):
  table.alignment = WD_TABLE_ALIGNMENT.CENTER
  table.autofit = False

  for r_idx, row in enumerate(table.rows):
    if r_idx == 0:
      make_row_header(row)
    else:
      make_row_cant_split(row)

    is_zebra = r_idx > 0 and r_idx % 2 == 1
    bg_color = (
        header_bg
        if r_idx == 0
        else ('F9FAFB' if is_zebra else 'FFFFFF')
    )

    for c_idx, cell in enumerate(row.cells):
      cell.width = col_widths[c_idx]
      set_cell_background(cell, bg_color)
      set_cell_margins(cell, top=100, bottom=100, left=120, right=120)

      tcPr = cell._tc.get_or_add_tcPr()
      tcBorders = parse_xml(
          f'<w:tcBorders {nsdecls("w")}>'
          f'<w:top w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
          f'<w:left w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
          f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
          f'<w:right w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
          f'</w:tcBorders>'
      )
      tcPr.append(tcBorders)

      p = cell.paragraphs[0]
      p.alignment = col_alignments[c_idx]
      p.paragraph_format.space_after = Pt(0)
      p.paragraph_format.line_spacing = 1.15

      for run in p.runs:
        run.font.name = 'Arial'
        if r_idx == 0:
          run.font.size = Pt(9)
          run.font.bold = True
          run.font.color.rgb = RGBColor(255, 255, 255)
        else:
          run.font.size = Pt(9)
          run.font.color.rgb = RGBColor(40, 40, 40)


def populate_table_data(table, data):
  for r_idx, row_data in enumerate(data):
    row = table.rows[r_idx]
    for c_idx, val in enumerate(row_data):
      cell = row.cells[c_idx]
      p = cell.paragraphs[0]
      p.text = str(val)


def build_report(output_filename='0788.HK_Equity_Research_Report.docx'):
  doc = Document()

  # 1. Page Margins (0.8 inches on all sides)
  sections = doc.sections
  for section in sections:
    section.top_margin = Inches(0.8)
    section.bottom_margin = Inches(0.8)
    section.left_margin = Inches(0.8)
    section.right_margin = Inches(0.8)

  # 2. Document Header / Title
  p_title = doc.add_paragraph()
  p_title.paragraph_format.space_before = Pt(0)
  p_title.paragraph_format.space_after = Pt(2)
  r_title = p_title.add_run('CHINA TOWER CORPORATION LIMITED (0788.HK)')
  r_title.font.name = 'Arial'
  r_title.font.size = Pt(22)
  r_title.font.bold = True
  r_title.font.color.rgb = RGBColor(16, 44, 87)  # Primary Accent

  p_sub = doc.add_paragraph()
  p_sub.paragraph_format.space_before = Pt(0)
  p_sub.paragraph_format.space_after = Pt(8)
  r_sub = p_sub.add_run(
      'INSTITUTIONAL EQUITY RESEARCH & FORENSIC AUDIT REPORT'
  )
  r_sub.font.name = 'Arial'
  r_sub.font.size = Pt(11)
  r_sub.font.bold = True
  r_sub.font.color.rgb = RGBColor(53, 89, 142)  # Secondary Accent

  # 3. Header Meta Box (2x2 Table)
  timestamp_str = datetime.now().strftime('%Y-%m-%d %H:%M UTC')
  meta_table = doc.add_table(rows=2, cols=2)
  meta_data = [
      [
          'Target Entity: China Tower Corporation Ltd. (0788.HK)',
          'Sector: Telecommunications Infrastructure',
      ],
      [
          f'Report Timestamp: {timestamp_str}',
          'Quality Score: 87.5% (GREAT) | Primary Moat: Co-Location Scale &'
          ' State Monopoly',
      ],
  ]
  populate_table_data(meta_table, meta_data)
  format_table(
      meta_table,
      [Inches(3.45), Inches(3.45)],
      [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT],
      header_bg='F4F6F9',
      border_color='D1D5DB',
  )

  # Style meta table text
  for r_idx, row in enumerate(meta_table.rows):
    for cell in row.cells:
      for p in cell.paragraphs:
        for run in p.runs:
          run.font.size = Pt(9)
          run.font.bold = True
          run.font.color.rgb = RGBColor(16, 44, 87)

  doc.add_paragraph().paragraph_format.space_after = Pt(4)

  # Executive Callout Box
  add_callout_box(doc, [
      'EXECUTIVE AUDIT SUMMARY & CORE INVESTMENT THESIS',
      (
          'China Tower Corporation Limited (0788.HK) operates as an'
          ' indispensable, state-backed utility framework controlling over 90%'
          " of mainland China's passive wireless telecommunications tower"
          ' infrastructure. By consolidating the tower assets of China Mobile,'
          ' China Telecom, and China Unicom, China Tower converts passive'
          ' infrastructure leasing into highly predictable, subscription-like'
          ' cash flows. As major 5G macro construction moderates, capital'
          ' intensity (CapEx/OCF) has dropped from 96.6% down to 63.5%,'
          ' unlocking substantial free cash flow. With cash balances'
          ' exceeding total financial debt (transitioning into a Net Cash'
          ' position of RMB 13.6B in FY2025) and dividend payout ratios raised'
          ' to 77%, China Tower represents an ultra-defensive, high-cash-conversion'
          " franchise with a 204.3% Owner's Earnings conversion ratio."
      ),
  ])

  # ---------------------------------------------------------
  # MODULE 1: BUSINESS MODEL & OPERATIONAL ARCHITECTURE
  # ---------------------------------------------------------
  add_h1(doc, 'MODULE 1: BUSINESS MODEL & OPERATIONAL ARCHITECTURE')

  add_h2(doc, '1.1 Proprietary Product & Service Stack (What)')
  add_p(
      doc,
      'China Tower Corporation Limited operates an integrated infrastructure'
      " platform organized around its core 'One Core and Two Wings' strategic"
      ' corporate framework. The enterprise deconstructs its operational'
      ' delivery across four primary business pillars:',
  )
  add_p(
      doc,
      '• Tower Business (Core): Provision of macro tower site space, micro'
      ' tower sites, power distribution systems, and civil infrastructure to'
      ' Wireless Telecommunications System Providers (TSPs). Passive towers'
      ' host carrier antennas, remote radio units (RRUs), and base station'
      ' equipment.',
      bold=True,
  )
  add_p(
      doc,
      '• Indoor Distributed Antenna System (DAS) Business: Engineering and'
      ' operational delivery of indoor wireless coverage solutions across'
      ' commercial real estate, transportation hubs, subways, and high-speed'
      ' railway tunnels.',
      bold=True,
  )
  add_p(
      doc,
      '• Smart Tower Business (Wing 1): Commercializing tower site assets,'
      ' edge computing capacity, and spatial monitoring sensors for mid-band'
      ' visual sensing across environmental protection, forestry, flood'
      ' prevention, and transportation.',
      bold=True,
  )
  add_p(
      doc,
      '• Energy Business (Wing 2): Deploying tower power infrastructure,'
      ' battery storage systems, and smart charging networks to deliver'
      ' electric two-wheeler battery swapping services (for food delivery and'
      " courier fleets) and enterprise power backup ('Energy Butler').",
      bold=True,
  )

  add_h2(doc, '1.2 Revenue Mix & Divisional Strategic Roles')
  add_p(
      doc,
      'The consolidated operating revenue mix demonstrates steady growth and'
      ' diversification from core macro towers toward high-margin digital'
      ' monitoring and energy services:',
  )

  rev_table = doc.add_table(rows=6, cols=6)
  rev_data = [
      [
          'Strategic Business Division',
          'FY2023 (RMB M)',
          'FY2024 (RMB M)',
          'FY2025 (RMB M)',
          'FY2025 Share (%)',
          'Strategic Structural Role',
      ],
      [
          'Tower Business (Macro)',
          '75,023',
          '75,689',
          '75,498',
          '75.2%',
          'Core cash cow; passive macro leasing',
      ],
      [
          'DAS Business (Indoor)',
          '7,140',
          '8,430',
          '9,928',
          '9.9%',
          'High-density venue coverage expansion',
      ],
      [
          'Smart Tower Business',
          '7,283',
          '8,911',
          '10,172',
          '10.1%',
          'High-margin spatial AI & edge sensing',
      ],
      [
          'Energy Business',
          '4,214',
          '4,477',
          '4,813',
          '4.8%',
          'E-two-wheeler battery swapping & power backup',
      ],
      [
          'Total Operating Revenue',
          '94,009',
          '97,772',
          '100,411',
          '100.0%',
          'Consolidated operating revenue engine',
      ],
  ]
  populate_table_data(rev_table, rev_data)
  format_table(
      rev_table,
      [
          Inches(1.6),
          Inches(0.9),
          Inches(0.9),
          Inches(0.9),
          Inches(0.9),
          Inches(1.7),
      ],
      [
          WD_ALIGN_PARAGRAPH.LEFT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.LEFT,
      ],
  )

  add_h2(doc, '1.3 Economic Utility & Pain Points Solved (Why)')
  add_p(
      doc,
      'China Tower resolves fundamental capital allocation and operational'
      " bottlenecks for China's three state-owned telecom operators:",
  )
  add_p(
      doc,
      "1. Elimination of Duplicate CapEx: Prior to China Tower's inception in"
      ' 2014, China Mobile, China Telecom, and China Unicom independently'
      ' acquired land rights, erected redundant steel towers, and established'
      ' separate utility grid connections. Co-location sharing reduces total'
      ' capital expenditure per site by over 40% to 50%.',
  )
  add_p(
      doc,
      '2. Site Access & Permitting Friction: Municipal zoning and site'
      ' procurement represent major deployment bottlenecks. China Tower'
      ' leverages state-backed municipal co-coordination rights to secure'
      ' strategic rooftop, street-pole, and highway rights-of-way.',
  )
  add_p(
      doc,
      '3. Tangible Tenant ROI Multipliers: Additional tenants added to existing'
      " towers ('tenancy ratio expansion') require minimal incremental capital"
      ' expenditure (~10% to 15% of initial build cost), dropping incremental'
      ' rental revenues almost directly into operating EBITDA.',
  )

  add_h2(doc, '1.4 Operational Delivery & Monetization Engine (How)')
  add_p(
      doc,
      'Monetization is executed through multi-year Commercial Pricing'
      ' Agreements with telecom operators. Under these agreements (5-year'
      ' contractual terms through end of 2027), base price discounts are'
      ' offered for co-located sites (e.g., 30% to 40% base rental discounts'
      ' for shared towers). Rentals are collected monthly in advance, yielding'
      ' a negative cash conversion cycle (-21.0 days in FY2025).',
  )

  # ---------------------------------------------------------
  # MODULE 2: INDUSTRY ARCHITECTURE & VALUE CHAIN
  # ---------------------------------------------------------
  add_h1(doc, 'MODULE 2: INDUSTRY ARCHITECTURE & VALUE CHAIN')

  add_h2(doc, '2.1 TAM & Macro Growth Vectors')
  add_p(
      doc,
      'The total addressable market for telecommunications infrastructure in'
      ' mainland China is virtually fully covered by China Tower. Market'
      ' expansion is driven by four secular growth vectors: (1) 5G network'
      ' densification and mid-band radio upgrades; (2) 5G-Advanced and'
      ' satellite-terrestrial integration; (3) IoT and AI spatial video'
      " monitoring under state 'Digital China' mandates; and (4) urban green"
      ' mobility battery swapping infrastructure.',
  )

  add_h2(doc, '2.2 Value Chain Profit Pool Mapping')
  add_p(
      doc,
      'Deconstructing the telecom infrastructure value chain reveals'
      ' significant margin divergence across nodes:',
  )

  vc_table = doc.add_table(rows=6, cols=6)
  vc_data = [
      [
          'Value Chain Node',
          'Primary Participants',
          'Gross Margin Profile',
          'Capital Intensity',
          'Profit Pool Concentration',
          'Structural Control Level',
      ],
      [
          'Raw Materials & Steel Fabrication',
          'Local Steel Fabricators',
          '8.0% - 12.0%',
          'Moderate',
          'Low (Commoditized Valley)',
          'Low Control',
      ],
      [
          'Active Radio Equipment',
          'Huawei, ZTE, Ericsson',
          '25.0% - 35.0%',
          'High R&D',
          'Moderate-High',
          'High Tech Moat',
      ],
      [
          'Passive Infrastructure Leasing',
          'China Tower Corporation',
          '33.0% - 35.0%',
          'High Capital',
          'High (High-Margin Mountain)',
          'Absolute Monopoly Control',
      ],
      [
          'Telecom Carrier Operations',
          'China Mobile, Telecom, Unicom',
          '28.0% - 32.0%',
          'High Spectrum',
          'High Revenue / Moderated Margin',
          'High Buyer Power',
      ],
      [
          'Enterprise Edge Sensing',
          'China Tower Smart Tower',
          '40.0% - 50.0%',
          'Low-Moderate',
          'Expanding Profit Pool',
          'High Growth Potential',
      ],
  ]
  populate_table_data(vc_table, vc_data)
  format_table(
      vc_table,
      [
          Inches(1.5),
          Inches(1.2),
          Inches(1.0),
          Inches(1.0),
          Inches(1.2),
          Inches(1.0),
      ],
      [
          WD_ALIGN_PARAGRAPH.LEFT,
          WD_ALIGN_PARAGRAPH.LEFT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.LEFT,
          WD_ALIGN_PARAGRAPH.LEFT,
          WD_ALIGN_PARAGRAPH.LEFT,
      ],
  )

  add_h2(doc, '2.3 Market Share & Competitive Matrix')
  add_p(
      doc,
      'China Tower holds an absolute market share exceeding 90% in domestic'
      ' passive tower infrastructure:',
  )

  ms_table = doc.add_table(rows=4, cols=5)
  ms_data = [
      [
          'Industry Participant',
          'Market Share (Mainland)',
          'Primary Operating Focus',
          'Strategic Competitive Strength',
          'Core Structural Vulnerability',
      ],
      [
          'China Tower Corporation Ltd.',
          '>90.0%',
          'Macro Towers, DAS, Smart Tower, Energy',
          'State-mandated co-location, site density',
          '5-year regulatory pricing resets',
      ],
      [
          'Independent / Regional Providers',
          '<5.0%',
          'Niche commercial DAS, private networks',
          'Local property access agility',
          'Lack of national carrier integration',
      ],
      [
          'Carrier-Retained Infrastructure',
          '<5.0%',
          'Specialized military / proprietary lines',
          'Direct carrier operational control',
          'Inefficient co-location economics',
      ],
  ]
  populate_table_data(ms_table, ms_data)
  format_table(
      ms_table,
      [Inches(1.5), Inches(1.0), Inches(1.5), Inches(1.5), Inches(1.4)],
      [
          WD_ALIGN_PARAGRAPH.LEFT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.LEFT,
          WD_ALIGN_PARAGRAPH.LEFT,
          WD_ALIGN_PARAGRAPH.LEFT,
      ],
  )

  # ---------------------------------------------------------
  # MODULE 3: CORPORATE BIOGRAPHY & GOVERNANCE
  # ---------------------------------------------------------
  add_h1(doc, 'MODULE 3: CORPORATE BIOGRAPHY & GOVERNANCE')

  add_h2(doc, '3.1 Chronological Narrative Biography')
  add_p(doc, 'Chapter 1: Founding DNA & Asset Consolidation (2014-2017)')
  add_p(
      doc,
      'China Tower Corporation Limited was established in July 2014 under the'
      ' direct leadership of the Ministry of Industry and Information'
      ' Technology (MIIT) and the State-owned Assets Supervision and'
      ' Administration Commission (SASAC). In October 2015, the enterprise'
      ' executed a landmark asset transaction, acquiring existing tower and'
      ' power assets from China Mobile, China Unicom, and China Telecom valued'
      ' at over RMB 230 billion in exchange for equity shares and cash'
      ' considerations.',
  )

  add_p(
      doc, 'Chapter 2: HKEX Public Listing & Two Wings Expansion (2018-2024)'
  )
  add_p(
      doc,
      'On August 8, 2018, China Tower listed on the Main Board of the Hong Kong'
      ' Stock Exchange (Stock Code: 0788.HK), raising approximately US$ 6.9'
      ' billion in one of the world\'s largest telecommunications IPOs.'
      ' Following the listing, management initiated its "One Core and Two'
      ' Wings" corporate strategy, transforming passive towers into digital'
      ' intelligence nodes (Smart Tower) and building a nationwide'
      ' battery-swapping network for two-wheelers (Energy Business).',
  )

  add_p(
      doc,
      'Chapter 3: Capital Consolidation & Financial Maturation (2025-2026)',
  )
  add_p(
      doc,
      'In February 2025, China Tower completed a 10-to-1 share consolidation'
      ' and capital reduction, reducing total issued share capital from'
      ' 176,008,471,024 shares to 17,600,847,102 shares. This corporate action'
      ' improved the nominal share trading structure and reduced market'
      ' transaction friction. By year-end FY2025, cash balances surpassed'
      ' total financial debt, positioning the firm in a Net Cash stance.',
  )

  add_h2(doc, '3.2 Governance Structure & Stakeholder Alignment')
  add_p(
      doc,
      'Institutional shareholding is highly concentrated among state entities'
      ' and major telecom clients:',
  )

  gov_table = doc.add_table(rows=6, cols=5)
  gov_data = [
      [
          'Shareholder / Stakeholder',
          'Equity Stake (%)',
          'Voting Power',
          'Board Representation',
          'Alignment Evaluation & LTI Linkage',
      ],
      [
          'China Mobile Company Limited',
          '27.93%',
          '27.93%',
          'Executive & Non-Exec Seats',
          'Parent & primary client; aligned on coverage & cost',
      ],
      [
          'China Telecom Corporation Ltd.',
          '20.65%',
          '20.65%',
          'Non-Executive Seats',
          'Major client; co-location savings alignment',
      ],
      [
          'China Unicom Corporation Ltd.',
          '20.50%',
          '20.50%',
          'Non-Executive Seats',
          'Major client; shared infrastructure savings',
      ],
      [
          'China Reform Holdings Corp. Ltd.',
          '4.41%',
          '4.41%',
          'State Supervisory Role',
          'State governance & strategic asset oversight',
      ],
      [
          'Public H Shareholders',
          '26.51%',
          '26.51%',
          'Independent Directors',
          'High dividend payout ratio alignment (77% in FY2025)',
      ],
  ]
  populate_table_data(gov_table, gov_data)
  format_table(
      gov_table,
      [Inches(1.6), Inches(0.9), Inches(0.9), Inches(1.5), Inches(2.0)],
      [
          WD_ALIGN_PARAGRAPH.LEFT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.LEFT,
          WD_ALIGN_PARAGRAPH.LEFT,
      ],
  )

  # ---------------------------------------------------------
  # MODULE 4: BALANCE SHEET FORTITUDE & FINANCIAL LEVERAGE
  # ---------------------------------------------------------
  add_h1(doc, 'MODULE 4: BALANCE SHEET FORTITUDE & FINANCIAL LEVERAGE')

  add_h2(doc, '4.1 Comprehensive Financial Debt Ledger')
  add_p(
      doc,
      'Applying the Comprehensive Financial Debt Rule (incorporating IFRS 16 /'
      ' ASC 842 capitalized right-of-use lease liabilities):',
  )
  add_p(
      doc,
      'Total Financial Debt = Short-Term Debt + Long-Term Debt + Capitalized'
      ' Right-of-Use Lease Liabilities',
  )

  solv_table = doc.add_table(rows=8, cols=5)
  solv_data = [
      [
          'Core Solvency Metric (RMB Million)',
          'FY2023',
          'FY2024',
          'FY2025',
          'Multi-Year Trend & Credit Health',
      ],
      [
          'Short-Term Debt & Current Borrowings',
          '37,570',
          '28,525',
          '31,409',
          'Active liquidity management',
      ],
      [
          'Long-Term Debt (Bonds/Notes/Loans)',
          '41,501',
          '41,084',
          '36,025',
          'Consistent debt paydown',
      ],
      [
          'Capitalized Right-of-Use Lease Liabilities',
          '15,555',
          '22,933',
          '23,026',
          'Land & property lease commitments',
      ],
      [
          'Total Comprehensive Financial Debt',
          '94,626',
          '92,542',
          '90,460',
          'Deleveraging trend (-4.4% over 2 years)',
      ],
      [
          '(-) Cash & Cash Equivalents',
          '6,842',
          '91,360',
          '104,069',
          'Substantial cash build from operations',
      ],
      [
          'Net Financial Debt / (Net Cash)',
          '87,784',
          '1,182',
          '(13,609)',
          'Shifted into Net Cash stance',
      ],
      [
          'Total Shareholder Equity',
          '195,769',
          '199,979',
          '203,908',
          'Solid equity base',
      ],
  ]
  populate_table_data(solv_table, solv_data)
  format_table(
      solv_table,
      [Inches(2.2), Inches(0.9), Inches(0.9), Inches(0.9), Inches(2.0)],
      [
          WD_ALIGN_PARAGRAPH.LEFT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.LEFT,
      ],
  )

  add_h2(doc, '4.2 Solvency Targets & Credit Horizons')
  add_p(
      doc,
      'Credit risk is evaluated using the Debt Clearance Horizon (Total Debt /'
      ' Operating Cash Flow):',
  )

  cred_table = doc.add_table(rows=4, cols=5)
  cred_data = [
      ["Solvency Metric", "FY2023", "FY2024", "FY2025", "Risk Threshold Audit"],
      [
          "Total Debt / Shareholder Equity (D/E)",
          "0.48x",
          "0.46x",
          "0.44x",
          "PASSED (Well below 1.0x ceiling)",
      ],
      [
          "Operating Cash Flow (OCF) Baseline",
          "RMB 32,840M",
          "RMB 49,468M",
          "RMB 51,200M",
          "High cash generation",
      ],
      [
          "Debt Clearance Horizon (Total Debt / OCF)",
          "2.88 yrs",
          "1.87 yrs",
          "1.77 yrs",
          "PASSED (Well below 4.0x Warning Flag)",
      ],
  ]
  populate_table_data(cred_table, cred_data)
  format_table(
      cred_table,
      [Inches(2.2), Inches(1.0), Inches(1.0), Inches(1.0), Inches(1.7)],
      [
          WD_ALIGN_PARAGRAPH.LEFT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.LEFT,
      ],
  )

  add_h2(doc, '4.3 3-Step DuPont Decomposition Vector')
  add_p(
      doc,
      'Deconstructing Return on Equity (ROE = Net Profit Margin x Asset Turnover'
      ' x Equity Multiplier):',
  )

  dup_table = doc.add_table(rows=5, cols=5)
  dup_data = [
      [
          'DuPont Return Layer',
          'FY2023',
          'FY2024',
          'FY2025',
          'Vector Structural Analysis',
      ],
      [
          '(1) Net Profit Margin (%)',
          '10.37%',
          '10.97%',
          '11.58%',
          'Operating efficiency expansion',
      ],
      [
          '(2) Asset Turnover Ratio (x)',
          '0.288x',
          '0.294x',
          '0.298x',
          'Utility-like steady asset turnover',
      ],
      [
          '(3) Equity Multiplier (x)',
          '1.67x',
          '1.66x',
          '1.65x',
          'Deleveraging financial leverage layer',
      ],
      [
          '(=) Return on Equity (ROE %)',
          '4.98%',
          '5.36%',
          '5.70%',
          'Steady upward return vector',
      ],
  ]
  populate_table_data(dup_table, dup_data)
  format_table(
      dup_table,
      [Inches(2.0), Inches(1.0), Inches(1.0), Inches(1.0), Inches(1.9)],
      [
          WD_ALIGN_PARAGRAPH.LEFT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.LEFT,
      ],
  )

  add_h2(doc, '4.4 Asset Substance & Impairment Risks')
  add_p(
      doc,
      'Goodwill and Net Intangible Assets represent less than 1.5% of total'
      ' assets (RMB 336,579 million in FY2025). Tangible Book Value Equity Core'
      ' stands at RMB 201,500 million (~98.8% of total equity). Balance sheet'
      ' fortitude is exceptionally high, backed by physical infrastructure and'
      ' net cash reserves.',
  )

  # ---------------------------------------------------------
  # MODULE 5: EARNINGS QUALITY & CASH FLOW
  # ---------------------------------------------------------
  add_h1(doc, 'MODULE 5: EARNINGS QUALITY & CASH FLOW')

  add_h2(doc, '5.1 Revenue-to-Cash Conversion Ledger')
  add_p(
      doc,
      "Calculating Owner's Earnings (OE = Net Income + D&A - Estimated"
      ' Maintenance CapEx):',
  )

  oe_table = doc.add_table(rows=6, cols=5)
  oe_data = [
      [
          'Cash Generation Metric (RMB Million)',
          'FY2023',
          'FY2024',
          'FY2025',
          'Multi-Year Average / Trend',
      ],
      [
          'Net Income Attributable to Owners',
          '9,750',
          '10,729',
          '11,630',
          'RMB 10,703M (+9.2% CAGR)',
      ],
      [
          '(+) Depreciation & Amortization (D&A)',
          '49,049',
          '50,229',
          '48,530',
          'RMB 49,269M',
      ],
      [
          '(-) Estimated Maintenance CapEx (75% D&A)',
          '(36,787)',
          '(37,672)',
          '(36,398)',
          'RMB (36,952M)',
      ],
      [
          "(=) Owner's Earnings (OE)",
          '22,012',
          '23,286',
          '23,762',
          'RMB 23,020M',
      ],
      [
          "Owner's Earnings Conversion Ratio (OE / Net Income)",
          '225.8%',
          '217.0%',
          '204.3%',
          '215.7% (Extremely high cash quality)',
      ],
  ]
  populate_table_data(oe_table, oe_data)
  format_table(
      oe_table,
      [Inches(2.5), Inches(0.9), Inches(0.9), Inches(0.9), Inches(1.7)],
      [
          WD_ALIGN_PARAGRAPH.LEFT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.LEFT,
      ],
  )

  add_h2(doc, '5.2 Capital Intensity & Operational Velocity')
  add_p(
      doc,
      'Tracking Gross Margin stability, CapEx intensity, and Working Capital'
      ' efficiency:',
  )

  ci_table = doc.add_table(rows=4, cols=5)
  ci_data = [
      [
          'Efficiency Metric',
          'FY2023',
          'FY2024',
          'FY2025',
          'Core Diagnostic Analysis',
      ],
      [
          'Gross Profit Margin (%)',
          '32.4%',
          '33.1%',
          '33.8%',
          '5Y GPM Standard Deviation (σ): 0.65% (Ultra-stable)',
      ],
      [
          'Capital Intensity Ratio (CapEx / OCF)',
          '96.6%',
          '64.6%',
          '63.5%',
          'Moderating capital intensity as 5G matures',
      ],
      [
          'Cash Conversion Cycle (CCC Days)',
          '-12.4 days',
          '-18.2 days',
          '-21.0 days',
          'Negative CCC due to carrier billing advances',
      ],
  ]
  populate_table_data(ci_table, ci_data)
  format_table(
      ci_table,
      [Inches(2.2), Inches(1.0), Inches(1.0), Inches(1.0), Inches(1.7)],
      [
          WD_ALIGN_PARAGRAPH.LEFT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.LEFT,
      ],
  )

  add_h2(doc, '5.3 Cash Efficiency Analysis')
  add_p(
      doc,
      "As major 5G macro construction moderates, China Tower's capital"
      ' allocation engine has transitioned into a cash-harvesting phase. Free'
      ' cash flow reached RMB 17,527 million in FY2024 and expanded further in'
      ' FY2025. Moderating capital intensity enables steady debt reduction and'
      ' elevated dividend distributions (77% payout ratio).',
  )

  # ---------------------------------------------------------
  # MODULE 6: STRATEGIC FRANCHISE MOAT & LONGEVITY
  # ---------------------------------------------------------
  add_h1(doc, 'MODULE 6: STRATEGIC FRANCHISE MOAT & LONGEVITY')

  add_h2(doc, '6.1 Structural Defense Matrix')
  add_p(
      doc,
      'Evaluating China Tower across 4 core competitive defense pillars:',
  )

  moat_table = doc.add_table(rows=5, cols=3)
  moat_data = [
      [
          'Defense Pillar',
          'Score (1-5)',
          'Strategic Evidence & Qualitative Evaluation',
      ],
      [
          'Customer Lock-In & Switching Cost Friction',
          '5 / 5',
          (
              'Active carrier antennas cannot be moved without severe network'
              ' outage; 5-year fixed terms.'
          ),
      ],
      [
          'Unit Economic Positioning & Scale Protections',
          '5 / 5',
          (
              'Monopolistic scale (>90% market share in China);'
              ' government-backed site access rights.'
          ),
      ],
      [
          'Competitive Advantage Period (CAP) Longevity',
          '4 / 5',
          (
              'Decades-long CAP supported by 5G densification, 6G development'
              ' roadmap, and spatial AI.'
          ),
      ],
      [
          'Antifragile Structural Resilience',
          '3.5 / 5',
          (
              'Highly resilient to macro shocks; primary vulnerability stems'
              ' from 5-year carrier pricing resets.'
          ),
      ],
  ]
  populate_table_data(moat_table, moat_data)
  format_table(
      moat_table,
      [Inches(2.2), Inches(0.9), Inches(3.8)],
      [
          WD_ALIGN_PARAGRAPH.LEFT,
          WD_ALIGN_PARAGRAPH.CENTER,
          WD_ALIGN_PARAGRAPH.LEFT,
      ],
  )

  add_h2(doc, '6.2 Quality Score Calculation & Asset Categorization')
  add_p(doc, '• Total Pillar Score: 17.5 / 20.0', bold=True)
  add_p(
      doc,
      '• Quality Score Formula: (17.5 / 20.0) * 100% = 87.5%',
      bold=True,
  )
  add_p(
      doc,
      '• Asset Categorization: GREAT (Quality Score >= 80.0%)',
      bold=True,
  )

  add_h2(doc, "6.3 The 10-Year Terminal Failure Vector ('The Kill Shot')")
  add_p(
      doc,
      'The single most probable structural catalyst that could impair China'
      " Tower's business model is a mandatory state-directed price reduction"
      ' during 5-year Commercial Pricing Agreement renewals (e.g., post-2027'
      ' renewal). Structural Vulnerability Score: 2.5 / 5 (Moderate).',
  )

  add_h2(doc, '6.4 Investment Business Quality Verdict')
  add_p(
      doc,
      'China Tower Corporation Limited is a premier infrastructure monopoly'
      ' converting passive site rentals into robust free cash flows. Capital'
      ' intensity is easing as 5G matures, driving net debt paydown and'
      ' dividend expansion. Operational Quality Synthesis: Ultra-defensive'
      ' utility franchise with unmatched scale, high cash conversion, and'
      ' state-backed site protection.',
  )

  # ---------------------------------------------------------
  # MODULE 7: INTRINSIC VALUATION & ACTION PRICE MATRIX
  # ---------------------------------------------------------
  add_h1(doc, 'MODULE 7: INTRINSIC VALUATION & ACTION PRICE MATRIX')

  add_h2(doc, '7.1 Quality-to-Penalty Translation Audit')
  add_p(doc, '• Max Margin of Safety (MoS) Penalty Cap = 20.0%')
  add_p(doc, '• Quality Score = 87.5% (0.8750)')
  add_p(
      doc,
      '• Calculated MoS Penalty Premium Formula: (1 - 0.8750) * 20.0% = 2.50%',
  )
  add_p(
      doc,
      'An 87.5% Quality Score yields a low 2.50% Margin of Safety Penalty'
      " Premium, reflecting the franchise's low risk profile.",
  )

  add_h2(doc, '7.2 First-Principles Valuation Inputs')
  add_p(
      doc,
      'Standardized valuation parameters for China Tower Corporation Limited'
      ' (`0788.HK`):',
  )

  val_table = doc.add_table(rows=11, cols=4)
  val_data = [
      [
          'Parameter Name',
          'Metric Value',
          'Currency / Unit',
          'Strategic Valuation Rationale',
      ],
      [
          "Baseline Owner's Earnings (OE_0)",
          '23,762.00',
          'RMB Million',
          'FY2025 Attributable Net Income + D&A - Maint CapEx',
      ],
      [
          'Total Diluted Shares Outstanding',
          '17,600.85',
          'Million Shares',
          'Post 10-to-1 share consolidation (17.601B shares)',
      ],
      [
          'Baseline OE Per Share (Reporting)',
          '1.350',
          'RMB / Share',
          'OE_0 divided by Shares Outstanding',
      ],
      [
          'FX Rate (RMB to HKD)',
          '1.0850',
          'Conversion Factor',
          '1 RMB = 1.085 HKD',
      ],
      [
          'Baseline OE Per Share (Market)',
          '1.465',
          'HKD / Share',
          'Converted to Market Currency (HKD)',
      ],
      [
          'Net Cash Per Share Floor',
          '0.839',
          'HKD / Share',
          'Net Cash (RMB 13,607M * 1.085 / 17,600.85M)',
      ],
      [
          'Sustainable OE Growth Rate (g)',
          '3.50%',
          'Annual Compound',
          'Conservative baseline reflecting 5G densification & Two Wings',
      ],
      [
          'Investment Horizon (n)',
          '3.0',
          'Years',
          'Standard buy-side valuation horizon',
      ],
      [
          'Terminal Yield Hurdle (Y_target)',
          '10.0%',
          'Exit Yield',
          'Equivalent to 10.0x EV/OE exit multiple',
      ],
      [
          'MoS Penalty Premium',
          '2.50%',
          'Penalty Rate',
          'Derived from Quality Score (87.5%)',
      ],
  ]
  populate_table_data(val_table, val_data)
  format_table(
      val_table,
      [Inches(2.2), Inches(1.0), Inches(1.2), Inches(2.5)],
      [
          WD_ALIGN_PARAGRAPH.LEFT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.LEFT,
          WD_ALIGN_PARAGRAPH.LEFT,
      ],
  )

  add_h2(doc, '7.3 First-Principles Value Bridge Narrative')
  add_p(
      doc,
      '• Projected Year 3 OE Per Share (Market) = HK$ 1.465 * (1 + 0.035)^3 ='
      ' HK$ 1.624',
  )
  add_p(
      doc,
      '• Year 3 Expected Enterprise Value (EV_3) = HK$ 1.624 / 0.10 = HK$'
      ' 16.24',
  )
  add_p(
      doc,
      '• Year 3 Expected Intrinsic Equity Value = EV_3 (HK$ 16.24) + Net Cash'
      ' Per Share (HK$ 0.839) = HK$ 17.08',
  )

  add_h2(doc, '7.4 Intrinsic Action Price Matrix')
  add_p(
      doc,
      'Discounted Intrinsic Entry Price Targets calculated via present value'
      ' formulas:',
  )
  add_p(doc, 'Formula: Adjusted Hurdle = Base Hurdle + MoS_Penalty_Premium')
  add_p(
      doc,
      'Formula: Action Target Price = Year 3 Expected Equity Value / ((1 +'
      ' Adjusted Hurdle)^3)',
  )

  act_table = doc.add_table(rows=6, cols=6)
  act_data = [
      [
          'Target Tier / Tier Name',
          'Base Hurdle Rate',
          'MoS Penalty',
          'Adjusted Required Hurdle',
          'Maximum Intrinsic Entry Price (HKD)',
          'Valuation Description / Rationale',
      ],
      [
          'Strong MoS Entry',
          '30.0%',
          '+2.50%',
          '32.50%',
          'HK$ 7.34',
          'High margin of safety target for defensive value accumulation',
      ],
      [
          'Standard Value Entry',
          '20.0%',
          '+2.50%',
          '22.50%',
          'HK$ 9.29',
          'Standard entry hurdle for high-quality utility franchise',
      ],
      [
          'Fair Value Threshold',
          '10.0%',
          '+2.50%',
          '12.50%',
          'HK$ 12.01',
          'Fair value baseline reflecting cost of equity and quality premium',
      ],
      [
          'Full Valuation / Exit Boundary',
          '4.0%',
          '+2.50%',
          '6.50%',
          'HK$ 14.14',
          'Upper boundary for holding; consider trimming above this price',
      ],
      [
          'Overvalued Boundary',
          '0.0%',
          '+2.50%',
          '2.50%',
          'HK$ 15.86',
          'Maximum intrinsic cap; capital liquidation threshold',
      ],
  ]
  populate_table_data(act_table, act_data)
  format_table(
      act_table,
      [
          Inches(1.5),
          Inches(0.8),
          Inches(0.8),
          Inches(1.0),
          Inches(1.1),
          Inches(1.7),
      ],
      [
          WD_ALIGN_PARAGRAPH.LEFT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.LEFT,
      ],
  )

  doc.save(output_filename)
  print(f"Report successfully built and saved as '{output_filename}'!")


if __name__ == '__main__':
  build_report()