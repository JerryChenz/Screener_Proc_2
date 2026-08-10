import datetime
import docx
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Inches, Pt, RGBColor


def build_report(output_filename="1880.HK_权益研究报告_中国中免.docx"):
  doc = Document()

  # 页边距设置：四周精确为 0.8 英寸
  for section in doc.sections:
    section.top_margin = Inches(0.8)
    section.bottom_margin = Inches(0.8)
    section.left_margin = Inches(0.8)
    section.right_margin = Inches(0.8)

  # --- XML 样式辅助函数 ---
  def set_cell_background(cell, hex_color):
    shading_xml = f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>'
    cell._tc.get_or_add_tcPr().append(parse_xml(shading_xml))

  def set_cell_margins(cell, top=100, bottom=100, left=120, right=120):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = parse_xml(
        f'<w:tcMar {nsdecls("w")}><w:top w:w="{top}" w:type="dxa"/><w:bottom'
        f' w:w="{bottom}" w:type="dxa"/><w:left w:w="{left}"'
        f' w:type="dxa"/><w:right w:w="{right}" w:type="dxa"/></w:tcMar>'
    )
    tcPr.append(tcMar)

  def set_table_borders(table, hex_color="D1D5DB"):
    tblPr = table._tbl.tblPr
    borders_xml = (
        f'<w:tblBorders {nsdecls("w")}><w:top w:val="single" w:sz="4"'
        f' w:space="0" w:color="{hex_color}"/><w:bottom w:val="single"'
        f' w:sz="4" w:space="0" w:color="{hex_color}"/><w:left w:val="none"/><w:right'
        ' w:val="none"/><w:insideH w:val="single" w:sz="4" w:space="0"'
        f' w:color="{hex_color}"/><w:insideV w:val="none"/></w:tblBorders>'
    )
    tblPr.append(parse_xml(borders_xml))

  def set_callout_borders(cell, hex_color="102C57"):
    tcPr = cell._tc.get_or_add_tcPr()
    borders_xml = (
        f'<w:tcBorders {nsdecls("w")}><w:left w:val="single" w:sz="24"'
        f' w:space="0" w:color="{hex_color}"/><w:top w:val="none"/><w:right'
        ' w:val="none"/><w:bottom w:val="none"/></w:tcBorders>'
    )
    tcPr.append(parse_xml(borders_xml))

  def make_table_robust(table):
    for i, row in enumerate(table.rows):
      trPr = row._tr.get_or_add_trPr()
      trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
      if i == 0:
        trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))

  def add_p(
      text="",
      space_before=0,
      space_after=4,
      bold=False,
      italic=False,
      color_rgb=(40, 40, 40),
      font_size=10,
      align=WD_ALIGN_PARAGRAPH.LEFT,
  ):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.15
    if text:
      run = p.add_run(text)
      run.font.name = "Microsoft YaHei"
      run.font.size = Pt(font_size)
      run.font.bold = bold
      run.font.italic = italic
      run.font.color.rgb = RGBColor(*color_rgb)
    return p

  def add_h1(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(16)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    run.font.name = "Microsoft YaHei"
    run.font.size = Pt(15)
    run.font.bold = True
    run.font.color.rgb = RGBColor(16, 44, 87)

    pPr = p._p.get_or_add_pPr()
    pbdr_xml = (
        f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12"'
        ' w:space="4" w:color="102C57"/></w:pBdr>'
    )
    pPr.append(parse_xml(pbdr_xml))
    return p

  def add_h2(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    run.font.name = "Microsoft YaHei"
    run.font.size = Pt(12.5)
    run.font.bold = True
    run.font.color.rgb = RGBColor(53, 89, 142)
    return p

  def add_h3(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    run.font.name = "Microsoft YaHei"
    run.font.size = Pt(10.5)
    run.font.bold = True
    run.font.color.rgb = RGBColor(16, 44, 87)
    return p

  def format_table(table, col_widths, alignments):
    set_table_borders(table, "D1D5DB")
    make_table_robust(table)
    for row_idx, row in enumerate(table.rows):
      is_header = row_idx == 0
      bg_color = (
          "102C57"
          if is_header
          else ("F9FAFB" if row_idx % 2 == 1 else "FFFFFF")
      )
      for col_idx, cell in enumerate(row.cells):
        set_cell_background(cell, bg_color)
        set_cell_margins(cell, top=100, bottom=100, left=120, right=120)
        if col_idx < len(col_widths):
          cell.width = Inches(col_widths[col_idx])
        align = (
            alignments[col_idx]
            if col_idx < len(alignments)
            else WD_ALIGN_PARAGRAPH.LEFT
        )
        for p in cell.paragraphs:
          p.alignment = align
          p.paragraph_format.space_before = Pt(2)
          p.paragraph_format.space_after = Pt(2)
          for run in p.runs:
            run.font.name = "Microsoft YaHei"
            if is_header:
              run.font.size = Pt(9)
              run.font.bold = True
              run.font.color.rgb = RGBColor(255, 255, 255)
            else:
              run.font.size = Pt(9)
              run.font.color.rgb = RGBColor(40, 40, 40)

  def add_callout_box(text_tuples):
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = table.cell(0, 0)
    cell.width = Inches(6.9)
    set_cell_background(cell, "F0F4F8")
    set_callout_borders(cell, "102C57")
    set_cell_margins(cell, top=120, bottom=120, left=150, right=150)

    p0 = cell.paragraphs[0]
    p0.paragraph_format.space_before = Pt(2)
    p0.paragraph_format.space_after = Pt(2)
    p0.paragraph_format.line_spacing = 1.15

    for i, t in enumerate(text_tuples):
      if i == 0:
        p = p0
      else:
        p = cell.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.line_spacing = 1.15

      run = p.add_run(t[0])
      run.font.name = "Microsoft YaHei"
      run.font.size = Pt(9.5)
      run.font.bold = t[1] if len(t) > 1 else False
      run.font.italic = t[2] if len(t) > 2 else False
      run.font.color.rgb = (
          RGBColor(16, 44, 87)
          if (len(t) > 1 and t[1])
          else RGBColor(40, 40, 40)
      )

  # --- 文档页头与标题 ---
  add_p(
      "权益研究报告：中国中免",
      space_before=0,
      space_after=2,
      bold=True,
      color_rgb=(16, 44, 87),
      font_size=22,
  )
  add_p(
      "股票代码：1880.HK | 中国旅游集团中免股份有限公司",
      space_before=0,
      space_after=12,
      bold=True,
      color_rgb=(53, 89, 142),
      font_size=11,
  )

  # 页头元数据框
  meta_table = doc.add_table(rows=2, cols=2)
  meta_table.alignment = WD_TABLE_ALIGNMENT.CENTER
  set_table_borders(meta_table, "D1D5DB")

  timestamp_str = (
      datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%d %H:%M")
      + " UTC"
  )

  meta_data = [
      [
          ("目标实体：", True),
          ("中国中免 (1880.HK)", False),
          ("行业板块：", True),
          ("非必需消费 / 旅游零售", False),
      ],
      [
          ("报告时间戳：", True),
          (timestamp_str, False),
          ("质量得分：", True),
          ("85.00% (优秀) | 护城河载体：规模与牌照", False),
      ],
  ]

  for r_idx in range(2):
    row = meta_table.rows[r_idx]
    for c_idx in range(2):
      cell = row.cells[c_idx]
      cell.width = Inches(3.45)
      set_cell_background(cell, "F4F6F9")
      set_cell_margins(cell, top=80, bottom=80, left=100, right=100)
      p = cell.paragraphs[0]
      p.paragraph_format.space_before = Pt(2)
      p.paragraph_format.space_after = Pt(2)

      items = meta_data[r_idx][c_idx * 2 : (c_idx + 1) * 2]
      for text, is_bold in items:
        r = p.add_run(text)
        r.font.name = "Microsoft YaHei"
        r.font.size = Pt(9)
        r.font.bold = is_bold
        r.font.color.rgb = (
            RGBColor(16, 44, 87) if is_bold else RGBColor(40, 40, 40)
        )

  add_p("", space_before=6, space_after=6)

  # 执行摘要标注框
  add_callout_box([
      ("执行摘要与运营定性", True, False),
      (
          "中国中免（1880.HK）代表了一家主导中国旅游零售市场80%以上份额的优质战略特许经营企业。"
          "公司将极具优势的采购规模效应与极其稳固的资产负债表相结合，持有人民币 295"
          " 亿元的净现金，几乎不存在偿债风险。随着海南大型免税城建设的完成，资本密集度已显著下降，释放出高速度的所有者收益（Owner's"
          " Earnings）。根据我们的内在价值评估框架，给予其 HK$36.11"
          " 的合理价值上限及 HK$23.77 的标准价值买入门槛。",
          False,
          False,
      ),
  ])

  add_p("", space_before=8, space_after=8)

  # --- 模块 1：商业模式与运营架构 ---
  add_h1("模块 1：商业模式与运营架构")

  add_h2("1.1 核心产品与服务组合")
  add_p(
      "中国中免（中国旅游集团中免股份有限公司）在中国大陆、海南自贸港及各大国际交通枢纽运营着一体化的旅游零售平台。"
      "其产品组合集中在五大核心品类的旅游零售和免税商品：香水化妆品、时尚品及配饰、香烟美酒、贵重珠宝手表以及食品/其他。"
      "其专有运营基础设施由集中化国际采购、免税保税仓储以及多渠道零售平台（线下机场/市区免税店、海南离岛免税综合体及"
      " CDF 会员购等线上免税/有税电商应用）共同驱动。"
  )

  add_h2("1.2 按产品部门划分的收入集中度")

  rev_table = doc.add_table(rows=6, cols=3)
  rev_table.alignment = WD_TABLE_ALIGNMENT.CENTER
  rev_headers = ["产品部门", "收入集中度 (%)", "战略结构性定位"]
  for idx, text in enumerate(rev_headers):
    rev_table.cell(0, idx).paragraphs[0].text = text

  rev_data = [
      [
          "香水化妆品",
          "63.5%",
          "高客流核心引流品类与复购需求引擎",
      ],
      [
          "时尚品及配饰",
          "19.2%",
          "高毛利奢侈品增长向量与品牌形象锚点",
      ],
      [
          "香烟美酒",
          "8.8%",
          "具免税价格优势的高客单价优质品类",
      ],
      [
          "贵重珠宝手表",
          "5.5%",
          "长货架期的高端奢华渴望型品类",
      ],
      [
          "食品、烟草及其他",
          "3.0%",
          "冲动型结账随手购与便利零售",
      ],
  ]
  for r_idx, row in enumerate(rev_data):
    for c_idx, val in enumerate(row):
      rev_table.cell(r_idx + 1, c_idx).paragraphs[0].text = val

  format_table(
      rev_table,
      [2.0, 1.8, 3.1],
      [
          WD_ALIGN_PARAGRAPH.LEFT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.LEFT,
      ],
  )

  add_p("", space_before=6, space_after=6)

  add_h2("1.3 经济效用与解决的痛点")
  add_p(
      "消费者在传统国内有税零售市场购买进口高端/奢侈品牌时，面临着高昂的进口关税、增值税（VAT）和消费税。"
      "而全球奢侈品牌方在非正规国内渠道中则面临着分销渠道碎片化、品牌价值稀释以及假货风险。"
  )
  add_p(
      "中国中免通过免税特权，为消费者提供相比国内有税零售价具备 15%–35%"
      " 折扣的正品奢侈品。"
      "对于全球品牌商（如 LVMH、雅诗兰黛、欧莱雅、开云集团、历峰集团等），在国家批准的独家牌照和可控零售展示的保障下，"
      "中国中免是其连接中国消费能力的集中化、高流量的核心通路。"
  )

  # --- 模块 2：行业架构与产业链 ---
  add_h1("模块 2：行业架构与产业链")

  add_h2("2.1 可寻址市场总量（TAM）与增长向量")
  add_p(
      "在疫情前，中国旅游零售和免税购物的总可寻址市场（TAM）估计为 800 亿至 1000"
      " 亿元人民币。"
      "在海南自由贸易港全岛封关运作、出境国际航班运力恢复以及市内免税店政策扩容的推动下，预估到"
      " 2030 年该市场将扩大至 1500 亿元人民币。"
  )

  add_h2("2.2 产业链利润池图谱")

  pool_table = doc.add_table(rows=6, cols=5)
  pool_table.alignment = WD_TABLE_ALIGNMENT.CENTER
  pool_headers = [
      "节点",
      "产业链阶段",
      "收入份额",
      "利润率概况",
      "利润池分类",
  ]
  for idx, text in enumerate(pool_headers):
    pool_table.cell(0, idx).paragraphs[0].text = text

  pool_data = [
      [
          "原材料 / 配方",
          "部件采购",
          "10%",
          "3 - 5%",
          "低谷（大宗商品化）",
      ],
      [
          "奢侈品牌商",
          "设计与IP控制",
          "35%",
          "25 - 35%",
          "高峰（核心控制点）",
      ],
      [
          "旅游零售商 (中免)",
          "主控免税平台",
          "35%",
          "30 - 33%",
          "高峰（规模守门人）",
      ],
      [
          "机场业主",
          "枢纽基础设施",
          "15%",
          "高抽成比例",
          "高峰（特许经营垄断）",
      ],
      [
          "第三方物流",
          "保税运输",
          "5%",
          "2 - 4%",
          "低谷（大宗商品化）",
      ],
  ]
  for r_idx, row in enumerate(pool_data):
    for c_idx, val in enumerate(row):
      pool_table.cell(r_idx + 1, c_idx).paragraphs[0].text = val

  format_table(
      pool_table,
      [1.8, 1.6, 1.1, 1.1, 1.3],
      [
          WD_ALIGN_PARAGRAPH.LEFT,
          WD_ALIGN_PARAGRAPH.LEFT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.LEFT,
      ],
  )

  add_p("", space_before=6, space_after=6)

  add_h2("2.3 竞争格局与市场份额矩阵")

  comp_table = doc.add_table(rows=6, cols=4)
  comp_table.alignment = WD_TABLE_ALIGNMENT.CENTER
  comp_headers = [
      "公司名称",
      "国家 / 业务范围",
      "市场份额 (%)",
      "核心竞争优势",
  ]
  for idx, text in enumerate(comp_headers):
    comp_table.cell(0, idx).paragraphs[0].text = text

  comp_data = [
      [
          "中国中免",
          "中国 / 全球领跑者",
          "82.0% (国内)",
          "独家牌照规模垄断与最低批发成本",
      ],
      [
          "Avolta (Dufry)",
          "全球 / 欧美地区",
          "12.0% (全球)",
          "全球机场门店网络与多业态零售",
      ],
      [
          "Lagardère (拉格代尔)",
          "全球 / 欧洲与亚洲",
          "8.0% (全球)",
          "旅行便利与餐饮服务一体化整合",
      ],
      [
          "海南本地国企",
          "中国 (海南)",
          "12.0% (区域)",
          "海南本地离岛免税经营特许权",
      ],
      [
          "乐天 & 新罗免税",
          "韩国",
          "10.0% (亚太)",
          "韩国市内与机场旅游零售网络",
      ],
  ]
  for r_idx, row in enumerate(comp_data):
    for c_idx, val in enumerate(row):
      comp_table.cell(r_idx + 1, c_idx).paragraphs[0].text = val

  format_table(
      comp_table,
      [1.8, 1.6, 1.2, 2.3],
      [
          WD_ALIGN_PARAGRAPH.LEFT,
          WD_ALIGN_PARAGRAPH.LEFT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.LEFT,
      ],
  )

  # --- 模块 3：公司发展史与治理结构 ---
  add_h1("模块 3：公司发展史与治理结构")

  add_h2("3.1 编年史式发展叙事")
  add_p(
      "中国中免前身为成立于1984年的中国免税品（集团）总公司（CDFG），隶属于文化和旅游部，"
      "是当时全国唯一经国务院批准开展免税品业务的国有专营企业。"
      "公司早期的运营基因以管理小型机场免税店和外交人员供应店为主，逐步在中国对外开放过程中建立了海关保税物流规范。"
  )
  add_p(
      "2009年，公司在上海证券交易所完成A股上市（601888.SH），原名中国国旅（CITS）。"
      "2017至2018年间发生了关键的战略转型：公司以15亿元人民币完成了对日上免税行（北京及上海机场免税业务）的收购，"
      "成功将中国核心机场免税渠道整合至统一平台。"
      "2019年，母公司剥离了低毛利的传统旅行社业务，将100%的资本配置聚焦于旅游零售，并正式更名为“中国旅游集团中免股份有限公司”。"
      "2020年，中国政府将海南离岛免税每年每人购物额度提升至10万元人民币，触发了历史性的资本支出扩张，"
      "中免相继建设了三亚二期项目及投资超50亿元人民币的海口国际免税城。"
      "2022年8月，公司成功在香港联合交易所完成H股二次上市（1880.HK），净募集资金约184亿港元，"
      "用以强化全球供应链、国际门店网络及数字化会员体系。"
  )

  add_h2("3.2 治理结构与利益绑定")

  gov_table = doc.add_table(rows=5, cols=4)
  gov_table.alignment = WD_TABLE_ALIGNMENT.CENTER
  gov_headers = [
      "股东 / 高管",
      "持股比例 (%)",
      "角色 / 类别",
      "利益绑定机制",
  ]
  for idx, text in enumerate(gov_headers):
    gov_table.cell(0, idx).paragraphs[0].text = text

  gov_data = [
      [
          "中国旅游集团有限公司 (母公司)",
          "53.30%",
          "中央企业控股母公司",
          "国资委国有资本收益与绩效指令",
      ],
      [
          "A股公众股东",
          "41.08%",
          "上交所自由流通股",
          "公开市场流动性与价格发现",
      ],
      [
          "H股公众股东",
          "5.62%",
          "港交所自由流通股",
          "国际机构资本利益协同",
      ],
      [
          "执行董事与高级管理人员",
          "<0.10%",
          "高级管理层",
          "国有企业绩效考核与长短期激励",
      ],
  ]
  for r_idx, row in enumerate(gov_data):
    for c_idx, val in enumerate(row):
      gov_table.cell(r_idx + 1, c_idx).paragraphs[0].text = val

  format_table(
      gov_table,
      [2.2, 1.1, 1.8, 1.8],
      [
          WD_ALIGN_PARAGRAPH.LEFT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.LEFT,
          WD_ALIGN_PARAGRAPH.LEFT,
      ],
  )

  # --- 模块 4：资产负债表韧性与财务杠杆 ---
  add_h1("模块 4：资产负债表韧性与财务杠杆")

  add_p(
      "综合财务债务规则：总债务 = 短期债务 + 长期债务 + 资本化使用权资产租赁负债（ASC"
      " 842 / IFRS 16）。"
      "租赁义务的纳入确保了机场零售特许经营网络能够准确反映在财务杠杆指标中。"
  )

  add_h2("4.1 核心偿债能力账簿")

  solv_table = doc.add_table(rows=8, cols=5)
  solv_table.alignment = WD_TABLE_ALIGNMENT.CENTER
  solv_headers = [
      "核心偿债能力指标",
      "2023",
      "2024",
      "2025",
      "趋势与信用健康度",
  ]
  for idx, text in enumerate(solv_headers):
    solv_table.cell(0, idx).paragraphs[0].text = text

  solv_data = [
      [
          "短期借款与一年内到期的非流动负债",
          "21.50亿元",
          "18.20亿元",
          "16.50亿元",
          "短期银行借款持续下降",
      ],
      [
          "长期借款",
          "15.00亿元",
          "14.50亿元",
          "14.00亿元",
          "长期债务结构稳定",
      ],
      [
          "资本化租赁负债 (IFRS 16)",
          "16.20亿元",
          "13.80亿元",
          "11.87亿元",
          "门店租赁履约义务下降",
      ],
      [
          "综合财务总债务",
          "52.70亿元",
          "46.50亿元",
          "42.37亿元",
          "负债端实现主动去杠杆",
      ],
      [
          "(-) 现金及短期投资",
          "318.00亿元",
          "325.00亿元",
          "337.81亿元",
          "巨额流动性现金缓冲",
      ],
      [
          "净财务债务",
          "(265.30亿元)",
          "(278.50亿元)",
          "(295.44亿元)",
          "极深厚净现金堡垒姿态",
      ],
      [
          "股东权益合计",
          "502.00亿元",
          "514.00亿元",
          "521.00亿元",
          "有形权益稳步扩张",
      ],
  ]
  for r_idx, row in enumerate(solv_data):
    for c_idx, val in enumerate(row):
      solv_table.cell(r_idx + 1, c_idx).paragraphs[0].text = val

  format_table(
      solv_table,
      [2.2, 1.0, 1.0, 1.0, 1.7],
      [
          WD_ALIGN_PARAGRAPH.LEFT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.LEFT,
      ],
  )

  add_p("", space_before=6, space_after=6)

  add_h2("4.2 偿债目标与信用周期")

  targ_table = doc.add_table(rows=4, cols=5)
  targ_table.alignment = WD_TABLE_ALIGNMENT.CENTER
  targ_headers = [
      "杠杆与覆盖比率",
      "2023",
      "2024",
      "2025",
      "风险阈值审计",
  ]
  for idx, text in enumerate(targ_headers):
    targ_table.cell(0, idx).paragraphs[0].text = text

  targ_data = [
      [
          "总债务 / 股东权益 (D/E)",
          "10.5%",
          "9.0%",
          "8.1%",
          "远低于保守的50%上限",
      ],
      [
          "经营活动现金流 (OCF)",
          "84.20亿元",
          "68.50亿元",
          "60.59亿元",
          "跨越宏观周期展现强劲造血能力",
      ],
      [
          "债务清偿周期 (年)",
          "0.63x",
          "0.68x",
          "0.70x",
          "极佳：债务清偿周期 < 1.0年",
      ],
  ]
  for r_idx, row in enumerate(targ_data):
    for c_idx, val in enumerate(row):
      targ_table.cell(r_idx + 1, c_idx).paragraphs[0].text = val

  format_table(
      targ_table,
      [2.2, 0.9, 0.9, 0.9, 2.0],
      [
          WD_ALIGN_PARAGRAPH.LEFT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.LEFT,
      ],
  )

  add_p("", space_before=6, space_after=6)

  add_h2("4.3 三步杜邦分析分解")

  dup_table = doc.add_table(rows=5, cols=5)
  dup_table.alignment = WD_TABLE_ALIGNMENT.CENTER
  dup_headers = [
      "杜邦分析回报层",
      "2023",
      "2024",
      "2025",
      "向量结构分析",
  ]
  for idx, text in enumerate(dup_headers):
    dup_table.cell(0, idx).paragraphs[0].text = text

  dup_data = [
      [
          "(1) 净利润率 (%)",
          "10.05%",
          "7.65%",
          "6.68%",
          "宏观低谷期的经营效率",
      ],
      [
          "(2) 资产周转率 (次)",
          "0.88x",
          "0.72x",
          "0.68x",
          "门店铺设完成后的资产周转速度",
      ],
      [
          "(3) 权益乘数 (倍)",
          "1.54x",
          "1.48x",
          "1.45x",
          "稳健保守的财务杠杆",
      ],
      [
          "(=) 净资产收益率 (ROE %)",
          "13.62%",
          "8.16%",
          "6.58%",
          "勾稽对齐的杜邦基线",
      ],
  ]
  for r_idx, row in enumerate(dup_data):
    for c_idx, val in enumerate(row):
      dup_table.cell(r_idx + 1, c_idx).paragraphs[0].text = val

  format_table(
      dup_table,
      [2.2, 0.9, 0.9, 0.9, 2.0],
      [
          WD_ALIGN_PARAGRAPH.LEFT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.LEFT,
      ],
  )

  add_h2("4.4 资产实体与减值风险")
  add_p(
      "商誉（8.50亿元）+ 无形资产净额（18.20亿元）= 26.70亿元，仅占总资产（785"
      " 亿元）的 3.4%。"
      "核心有形账面价值权益 = 总权益（521.00亿元）减去无形资产/商誉（26.70亿元）="
      " 494.30 亿元纯有形权益价值。"
      "减值风险微乎其微。"
  )

  # --- 模块 5：盈利质量与现金流 ---
  add_h1("模块 5：盈利质量与现金流")

  add_h2("5.1 收入至现金转换账簿")

  conv_table = doc.add_table(rows=6, cols=5)
  conv_table.alignment = WD_TABLE_ALIGNMENT.CENTER
  conv_headers = [
      "现金生成指标",
      "2023",
      "2024",
      "2025",
      "三年均值 / 趋势",
  ]
  for idx, text in enumerate(conv_headers):
    conv_table.cell(0, idx).paragraphs[0].text = text

  conv_data = [
      [
          "净利润",
          "67.90亿元",
          "43.20亿元",
          "35.86亿元",
          "48.98亿元（3年均值）",
      ],
      [
          "(+) 折旧与摊销 (D&A)",
          "18.50亿元",
          "19.20亿元",
          "20.00亿元",
          "非现金会计加回项",
      ],
      [
          "(-) 预估维护性资本支出",
          "(12.00亿元)",
          "(12.50亿元)",
          "(13.00亿元)",
          "约占折旧摊销的65%维护率",
      ],
      [
          "(=) 所有者收益 (Owner's Earnings)",
          "74.40亿元",
          "49.90亿元",
          "42.86亿元",
          "55.72亿元（3年均值基准）",
      ],
      [
          "所有者收益转化率 (OE / 净利润)",
          "109.6%",
          "115.5%",
          "119.5%",
          "极佳：自由现金 > GAAP净利润",
      ],
  ]
  for r_idx, row in enumerate(conv_data):
    for c_idx, val in enumerate(row):
      conv_table.cell(r_idx + 1, c_idx).paragraphs[0].text = val

  format_table(
      conv_table,
      [2.3, 1.0, 1.0, 1.0, 1.6],
      [
          WD_ALIGN_PARAGRAPH.LEFT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.LEFT,
      ],
  )

  add_p("", space_before=6, space_after=6)

  add_h2("5.2 资本密集度与运营速度矩阵")

  vel_table = doc.add_table(rows=4, cols=5)
  vel_table.alignment = WD_TABLE_ALIGNMENT.CENTER
  vel_headers = [
      "效率与速度指标",
      "2023",
      "2024",
      "2025",
      "核心诊断分析",
  ]
  for idx, text in enumerate(vel_headers):
    vel_table.cell(0, idx).paragraphs[0].text = text

  vel_data = [
      [
          "毛利率 (%)",
          "31.8%",
          "30.7%",
          "32.8%",
          "5年毛利率标准差 (σ): 1.8%",
      ],
      [
          "资本密集度比率 (CapEx/OCF)",
          "24.9%",
          "21.9%",
          "21.0%",
          "轻资本型零售现金转化",
      ],
      [
          "现金循环周期 (CCC 天数)",
          "132天",
          "145天",
          "138天",
          "存货162天 + 应收8天 - 应付32天",
      ],
  ]
  for r_idx, row in enumerate(vel_data):
    for c_idx, val in enumerate(row):
      vel_table.cell(r_idx + 1, c_idx).paragraphs[0].text = val

  format_table(
      vel_table,
      [2.2, 0.9, 0.9, 0.9, 2.0],
      [
          WD_ALIGN_PARAGRAPH.LEFT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.LEFT,
      ],
  )

  add_h2("5.3 现金效率分析")
  add_p(
      "中国中免展示出卓越的盈利质量，持续将 110% 以上的报告 GAAP"
      " 净利润转化为真正的经济所有者收益（Owner's Earnings）。"
      "随着海南大型免税城的竣工，资本密集度已降至经营现金流的 ~21%"
      " 左右，公司已进入现金收获期，"
      "高速度的自由现金流可全额分红给股东或作为流动资金储备。"
  )

  # --- 模块 6：战略特许经营护城河与持久性 ---
  add_h1("模块 6：战略特许经营护城河与持久性")

  add_h2("6.1 结构性防御矩阵")

  moat_table = doc.add_table(rows=5, cols=3)
  moat_table.alignment = WD_TABLE_ALIGNMENT.CENTER
  moat_headers = ["核心支柱", "得分 (1-5)", "战略证据评估"]
  for idx, text in enumerate(moat_headers):
    moat_table.cell(0, idx).paragraphs[0].text = text

  moat_data = [
      [
          "客户锁定与转换成本壁垒",
          "3",
          "地理位置机场锁定与3000万+ CDF会员生态体系",
      ],
      [
          "单位经济定位与规模保护",
          "5",
          "全球最大的旅游零售规模，掌控最低采购成本",
      ],
      [
          "竞争优势期 (CAP) 持久性",
          "5",
          "国家免税牌照专营权与海南核心优质资产",
      ],
      [
          "反脆弱性结构韧性",
          "4",
          "向海南免税成功战略转型，且具备295亿元净现金缓冲",
      ],
  ]
  for r_idx, row in enumerate(moat_data):
    for c_idx, val in enumerate(row):
      moat_table.cell(r_idx + 1, c_idx).paragraphs[0].text = val

  format_table(
      moat_table,
      [2.3, 0.9, 3.7],
      [
          WD_ALIGN_PARAGRAPH.LEFT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.LEFT,
      ],
  )

  add_p("", space_before=6, space_after=6)

  add_h2("6.2 质量得分与资产分类")
  add_p("质量得分公式：Quality_Score = (支柱得分之和 / 20) * 100%")
  add_p(
      "支柱得分之和 = 3 + 5 + 5 + 4 = 17 / 20。计算所得质量得分 = 85.00%。"
      "资产分类：优秀 (GREAT，质量得分 >= 80.00%)。"
  )

  add_h2("6.3 十年终极失效向量（“致命一击”）")
  add_p(
      "毁灭性退化催化剂：核心系统失效点将是政府进行根本性的结构性放开，无条件向所有全球零售商开放免税经营牌照，"
      "同时永久取消中国大陆的进口奢侈品关税，从而剥夺了核心的 15%–35%"
      " 免税价格优势。"
      "结构脆弱性得分：2 / 5（由于国有控股和税收政策调控，发生概率极低）。"
  )

  add_h2("6.4 投资业务质量定性")
  add_p(
      "中国中免代表了一家优质战略特许经营企业，将中国旅游零售领域的近乎垄断规模与拥有"
      " 295 亿元人民币净现金的无杠杆资产负债表相结合。"
      "其经济引擎产生高速度的现金流且资本密集度低，受到国家监管壁垒和长期优质基础设施资产的天然保护。"
  )

  # --- 模块 7：内在价值估值与行动价格矩阵 ---
  add_h1("模块 7：内在价值估值与行动价格矩阵")

  add_h2("7.1 质量至安全边际惩罚折算")
  add_p("最大安全边际惩罚上限 = 20.0%")
  add_p(
      "安全边际惩罚溢价公式：MoS_Penalty_Premium = (1 - Quality_Score) *"
      " 20.0%"
  )
  add_p("计算所得安全边际惩罚溢价 = (1 - 0.8500) * 20.0% = 3.00%")

  add_h2("7.2 第一性原理估值输入参数")

  val_table = doc.add_table(rows=8, cols=4)
  val_table.alignment = WD_TABLE_ALIGNMENT.CENTER
  val_headers = [
      "估值参数",
      "数值",
      "单位 / 货币",
      "描述 / 依据",
  ]
  for idx, text in enumerate(val_headers):
    val_table.cell(0, idx).paragraphs[0].text = text

  val_data = [
      [
          "基线所有者收益 (OE_0)",
          "4,250.00",
          "百万元人民币",
          "最新归一化所有者收益基数",
      ],
      [
          "总发行股本",
          "2,068.80",
          "百万股",
          "A股与H股合计股本",
      ],
      [
          "汇率 (CNY 兑 HKD)",
          "1.1626",
          "比率",
          "货币折算系数 (1 CNY = 1.1626 HKD)",
      ],
      [
          "每股净现金底线",
          "16.60",
          "港元 / 股",
          "以交易货币计量的每股净现金",
      ],
      [
          "可持续OE增长率 (g)",
          "5.00%",
          "%",
          "针对旅游零售/周期性业务截断后的增长率",
      ],
      [
          "投资预测期 (n)",
          "3",
          "年",
          "标准预测跨度",
      ],
      [
          "终极收益率要求 (Y_target)",
          "10.00%",
          "%",
          "相当于 10x EV/OE 退出估值倍数",
      ],
  ]
  for r_idx, row in enumerate(val_data):
    for c_idx, val in enumerate(row):
      val_table.cell(r_idx + 1, c_idx).paragraphs[0].text = val

  format_table(
      val_table,
      [2.2, 1.1, 1.2, 2.4],
      [
          WD_ALIGN_PARAGRAPH.LEFT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.LEFT,
          WD_ALIGN_PARAGRAPH.LEFT,
      ],
  )

  add_p("", space_before=6, space_after=6)

  add_h2("7.3 第一性原理价值桥梁叙事")
  add_p(
      "第一性原理公式：(第3年 OE / 10% 终极收益率要求) + 每股净现金 = 第3年预期内在股权价值"
  )
  add_p(
      "• 每股初始OE (HKD) = (42.50亿元 / 20.688亿股) * 1.1626 = 2.39 港元"
  )
  add_p("• 预测第3年每股OE (HKD) = 2.39 * (1 + 0.05)^3 = 2.76 港元")
  add_p("• 第3年每股终极企业价值 (EV_3) = 2.76 / 0.10 = 27.64 港元")
  add_p("• 第3年预期内在股权价值 = 27.64 + 16.60 = 44.24 港元")

  add_h2("7.4 内在行动价格矩阵")

  act_table = doc.add_table(rows=6, cols=6)
  act_table.alignment = WD_TABLE_ALIGNMENT.CENTER
  act_headers = [
      "目标层级",
      "基础回报门槛",
      "安全边际惩罚",
      "调整后门槛",
      "最高内在价格 (HKD)",
      "估值描述 / 依据",
  ]
  for idx, text in enumerate(act_headers):
    act_table.cell(0, idx).paragraphs[0].text = text

  act_data = [
      [
          "强安全边际买入",
          "30.0%",
          "+3.00%",
          "33.00%",
          "HK$18.81",
          "要求33%年化回报率的最高买入价格",
      ],
      [
          "标准价值买入",
          "20.0%",
          "+3.00%",
          "23.00%",
          "HK$23.77",
          "提供坚实安全边际缓冲的保守买入目标",
      ],
      [
          "合理价值上限",
          "10.0%",
          "+3.00%",
          "13.00%",
          "HK$30.66",
          "13%调整后门槛下的合理内在价值基线",
      ],
      [
          "充分估值 / 卖出边界",
          "4.0%",
          "+3.00%",
          "7.00%",
          "HK$36.11",
          "合理价值上界；所需最低回报率低",
      ],
      [
          "高估边界",
          "0.0%",
          "+3.00%",
          "3.00%",
          "HK$40.49",
          "零超额回报临界点，高于此价格资产被高估",
      ],
  ]
  for r_idx, row in enumerate(act_data):
    for c_idx, val in enumerate(row):
      act_table.cell(r_idx + 1, c_idx).paragraphs[0].text = val

  format_table(
      act_table,
      [1.4, 0.8, 0.8, 0.9, 1.2, 1.8],
      [
          WD_ALIGN_PARAGRAPH.LEFT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.RIGHT,
          WD_ALIGN_PARAGRAPH.LEFT,
      ],
  )

  # 保存文档
  doc.save(output_filename)
  print(f"报告生成成功：{output_filename}")


if __name__ == "__main__":
  build_report()