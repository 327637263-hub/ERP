from datetime import date
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


OUT = Path("ERP产品规划与开发流程大纲.docx")

BLUE = RGBColor(46, 116, 181)
DARK_BLUE = RGBColor(31, 77, 120)
NAVY = RGBColor(11, 37, 69)
GRAY = RGBColor(90, 90, 90)
LIGHT_GRAY = "F2F4F7"
LIGHT_BLUE = "E8EEF5"
CALLOUT = "F4F6F9"
WHITE = "FFFFFF"


def set_run_font(run, size=None, bold=None, color=None, name="Microsoft YaHei"):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:ascii"), "Calibri")
    run._element.rPr.rFonts.set(qn("w:hAnsi"), "Calibri")
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if color is not None:
        run.font.color.rgb = color


def set_paragraph(p, before=0, after=6, line=1.10, align=None):
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = line
    if align is not None:
        p.alignment = align


def set_style_font(style, size, color=None, bold=None, name="Microsoft YaHei"):
    style.font.name = name
    style._element.rPr.rFonts.set(qn("w:ascii"), "Calibri")
    style._element.rPr.rFonts.set(qn("w:hAnsi"), "Calibri")
    style._element.rPr.rFonts.set(qn("w:eastAsia"), name)
    style.font.size = Pt(size)
    if color:
        style.font.color.rgb = color
    if bold is not None:
        style.font.bold = bold


def shade_cell(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_margins(cell, top=80, bottom=80, start=120, end=120):
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for m, v in {"top": top, "bottom": bottom, "start": start, "end": end}.items():
        node = tc_mar.find(qn(f"w:{m}"))
        if node is None:
            node = OxmlElement(f"w:{m}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(v))
        node.set(qn("w:type"), "dxa")


def set_cell_text(cell, text, bold=False, color=None, size=10.2):
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    p = cell.paragraphs[0]
    p.text = ""
    set_paragraph(p, before=0, after=0, line=1.12)
    run = p.add_run(text)
    set_run_font(run, size=size, bold=bold, color=color)
    set_cell_margins(cell)


def table_borders(table, color="D7DBE2", size="4"):
    tbl_pr = table._tbl.tblPr
    borders = tbl_pr.first_child_found_in("w:tblBorders")
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)
    for edge in ["top", "left", "bottom", "right", "insideH", "insideV"]:
        tag = f"w:{edge}"
        element = borders.find(qn(tag))
        if element is None:
            element = OxmlElement(tag)
            borders.append(element)
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), size)
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), color)


def set_table_widths(table, widths):
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    table.autofit = False
    tbl_pr = table._tbl.tblPr
    tbl_w = tbl_pr.first_child_found_in("w:tblW")
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:type"), "dxa")
    tbl_w.set(qn("w:w"), str(sum(widths)))

    tbl_ind = tbl_pr.first_child_found_in("w:tblInd")
    if tbl_ind is None:
        tbl_ind = OxmlElement("w:tblInd")
        tbl_pr.append(tbl_ind)
    tbl_ind.set(qn("w:type"), "dxa")
    tbl_ind.set(qn("w:w"), "120")

    grid = table._tbl.tblGrid
    for child in list(grid):
        grid.remove(child)
    for width in widths:
        col = OxmlElement("w:gridCol")
        col.set(qn("w:w"), str(width))
        grid.append(col)

    for row in table.rows:
        for idx, cell in enumerate(row.cells):
            tc_pr = cell._tc.get_or_add_tcPr()
            tc_w = tc_pr.first_child_found_in("w:tcW")
            if tc_w is None:
                tc_w = OxmlElement("w:tcW")
                tc_pr.append(tc_w)
            tc_w.set(qn("w:type"), "dxa")
            tc_w.set(qn("w:w"), str(widths[idx]))


def add_body_paragraph(doc, text, bold_prefix=None):
    p = doc.add_paragraph()
    set_paragraph(p)
    if bold_prefix and text.startswith(bold_prefix):
        r1 = p.add_run(bold_prefix)
        set_run_font(r1, bold=True, color=NAVY)
        r2 = p.add_run(text[len(bold_prefix):])
        set_run_font(r2)
    else:
        set_run_font(p.add_run(text))
    return p


def add_bullet(doc, text, level=0):
    p = doc.add_paragraph(style="List Bullet")
    set_paragraph(p, after=4, line=1.167)
    p.paragraph_format.left_indent = Inches(0.5 + level * 0.25)
    p.paragraph_format.first_line_indent = Inches(-0.25)
    set_run_font(p.add_run(text))
    return p


def add_number(doc, text):
    p = doc.add_paragraph(style="List Number")
    set_paragraph(p, after=4, line=1.167)
    p.paragraph_format.left_indent = Inches(0.5)
    p.paragraph_format.first_line_indent = Inches(-0.25)
    set_run_font(p.add_run(text))
    return p


def add_heading(doc, text, level=1):
    p = doc.add_paragraph(style=f"Heading {level}")
    if level == 1:
        set_paragraph(p, before=16, after=8)
    elif level == 2:
        set_paragraph(p, before=12, after=6)
    else:
        set_paragraph(p, before=8, after=4)
    return p.add_run(text)


def add_callout(doc, title, body):
    table = doc.add_table(rows=1, cols=1)
    set_table_widths(table, [9360])
    table_borders(table, color="D7DBE2", size="4")
    cell = table.cell(0, 0)
    shade_cell(cell, CALLOUT)
    set_cell_margins(cell, top=140, bottom=140, start=180, end=180)
    p = cell.paragraphs[0]
    p.text = ""
    set_paragraph(p, after=3, line=1.12)
    r1 = p.add_run(title + "：")
    set_run_font(r1, size=10.5, bold=True, color=NAVY)
    r2 = p.add_run(body)
    set_run_font(r2, size=10.5)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def add_key_value_table(doc, rows):
    table = doc.add_table(rows=len(rows), cols=2)
    set_table_widths(table, [1800, 7560])
    table_borders(table)
    for i, (label, value) in enumerate(rows):
        shade_cell(table.cell(i, 0), LIGHT_GRAY)
        set_cell_text(table.cell(i, 0), label, bold=True, color=NAVY)
        set_cell_text(table.cell(i, 1), value)
    return table


def add_matrix_table(doc, headers, rows, widths):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    set_table_widths(table, widths)
    table_borders(table)
    for idx, header in enumerate(headers):
        shade_cell(table.cell(0, idx), LIGHT_GRAY)
        set_cell_text(table.cell(0, idx), header, bold=True, color=NAVY, size=10)
    for r_idx, row in enumerate(rows, start=1):
        for c_idx, value in enumerate(row):
            set_cell_text(table.cell(r_idx, c_idx), value, size=9.6)
    return table


def add_page_break(doc):
    doc.add_page_break()


def configure_document(doc):
    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)
    section.header_distance = Inches(0.492)
    section.footer_distance = Inches(0.492)

    set_style_font(doc.styles["Normal"], 11)
    normal = doc.styles["Normal"]
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.10

    set_style_font(doc.styles["Heading 1"], 16, BLUE, True)
    doc.styles["Heading 1"].paragraph_format.space_before = Pt(16)
    doc.styles["Heading 1"].paragraph_format.space_after = Pt(8)

    set_style_font(doc.styles["Heading 2"], 13, BLUE, True)
    doc.styles["Heading 2"].paragraph_format.space_before = Pt(12)
    doc.styles["Heading 2"].paragraph_format.space_after = Pt(6)

    set_style_font(doc.styles["Heading 3"], 12, DARK_BLUE, True)
    doc.styles["Heading 3"].paragraph_format.space_before = Pt(8)
    doc.styles["Heading 3"].paragraph_format.space_after = Pt(4)

    header = section.header.paragraphs[0]
    set_paragraph(header, after=0)
    header.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r = header.add_run("ERP 产品规划与开发流程大纲")
    set_run_font(r, size=9, color=GRAY)

    footer = section.footer.paragraphs[0]
    set_paragraph(footer, after=0)
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = footer.add_run("内部规划文档 | 可作为 PRD 起草基础")
    set_run_font(r, size=9, color=GRAY)


def build_doc():
    doc = Document()
    configure_document(doc)

    p = doc.add_paragraph()
    set_paragraph(p, before=20, after=3)
    r = p.add_run("产品规划文档")
    set_run_font(r, size=11, bold=True, color=GRAY)

    p = doc.add_paragraph()
    set_paragraph(p, before=0, after=6)
    r = p.add_run("ERP 产品规划与开发流程大纲")
    set_run_font(r, size=24, bold=True, color=NAVY)

    p = doc.add_paragraph()
    set_paragraph(p, after=18)
    r = p.add_run("面向零基础创业者/项目负责人的第一版 ERP 建设指南")
    set_run_font(r, size=13, color=GRAY)

    add_key_value_table(
        doc,
        [
            ("文档定位", "产品经理视角的 ERP 项目启动大纲，用于明确模块边界、开发顺序和验收重点。"),
            ("推荐策略", "先做轻量 MVP，跑通采购、销售、库存、财务简版闭环，再逐步迭代。"),
            ("适用阶段", "立项调研、需求沟通、原型设计、开发排期、项目验收。"),
            ("生成日期", date.today().isoformat()),
        ],
    )

    add_callout(
        doc,
        "核心建议",
        "第一版不要追求大而全。先把客户、供应商、商品、采购入库、销售出库、库存变化、应收应付和基础报表做顺，系统才有继续扩展的地基。",
    )

    add_heading(doc, "一、ERP 项目目标", 1)
    add_body_paragraph(
        doc,
        "ERP 的本质，是把企业的人、财、物、订单、库存、采购、销售等业务数据用一个系统串起来，减少手工 Excel、重复录入和人工对账。",
    )
    add_body_paragraph(
        doc,
        "第一版目标：帮助企业统一管理客户、商品、库存、采购、销售和业务财务数据，让核心业务能够在线完成、可追踪、可统计。",
    )

    add_heading(doc, "二、第一版 MVP 范围", 1)
    add_body_paragraph(doc, "MVP 是最小可行版本。它不是简陋版本，而是只保留最关键的业务闭环。")
    for item in [
        "登录和用户权限",
        "客户、供应商、商品、仓库等基础资料",
        "采购订单与采购入库",
        "销售订单与销售出库",
        "库存查询、库存流水、库存预警",
        "应收款、应付款、收款、付款的简化记录",
        "销售、采购、库存、应收应付等基础报表",
    ]:
        add_bullet(doc, item)

    add_heading(doc, "三、核心模块设计", 1)
    add_matrix_table(
        doc,
        ["模块", "第一版功能", "业务价值"],
        [
            ("用户与权限", "登录、角色、权限、员工、操作日志", "控制数据安全，避免不同岗位看到或操作不该接触的数据。"),
            ("基础资料", "客户、供应商、商品、商品分类、仓库、单位", "为采购、销售、库存、财务提供统一数据来源。"),
            ("销售管理", "销售订单、销售出库、销售退货、应收款", "管理从客户下单到发货、收款的完整流程。"),
            ("采购管理", "采购订单、采购入库、采购退货、应付款", "管理从供应商下单到入库、付款的完整流程。"),
            ("库存管理", "库存查询、入库、出库、调拨、盘点、流水、预警", "让企业清楚知道有什么货、在哪里、数量如何变化。"),
            ("财务简版", "应收、应付、收款、付款、利润粗算", "先做业务财务，不做复杂会计系统，降低第一版难度。"),
            ("报表中心", "销售报表、采购报表、库存报表、排行、利润统计", "给老板和管理者提供经营视角。"),
        ],
        [1500, 4100, 3760],
    )

    add_heading(doc, "四、关键业务流程", 1)
    add_heading(doc, "1. 销售流程", 2)
    for step in [
        "新建客户资料，确认客户名称、联系人、电话、地址、账期等信息。",
        "新建销售订单，选择客户、商品、数量、价格、交货日期。",
        "审核销售订单，确认价格、库存、客户信用或账期是否合理。",
        "仓库执行销售出库，系统自动减少库存并生成库存流水。",
        "系统生成应收款，财务登记收款记录，订单进入完成或部分完成状态。",
    ]:
        add_number(doc, step)

    add_heading(doc, "2. 采购流程", 2)
    for step in [
        "新建供应商资料，维护联系人、结算方式、交期、采购品类。",
        "新建采购订单，选择供应商、商品、数量、采购价和预计到货日期。",
        "审核采购订单，确认采购价格、需求来源和预算。",
        "到货后执行采购入库，系统自动增加库存并生成库存流水。",
        "系统生成应付款，财务登记付款记录，采购订单进入完成或部分完成状态。",
    ]:
        add_number(doc, step)

    add_heading(doc, "3. 库存流程", 2)
    for item in [
        "采购入库会增加库存；销售出库会减少库存。",
        "库存调拨会减少调出仓库存，同时增加调入仓库存。",
        "库存盘点用于校准账面库存和实际库存之间的差异。",
        "库存流水必须记录每一次变化的来源单据、操作人、时间和数量。",
        "库存不足时，系统应阻止出库或提示需要审批。",
    ]:
        add_bullet(doc, item)

    add_page_break(doc)
    add_heading(doc, "五、产品页面清单", 1)
    add_matrix_table(
        doc,
        ["页面", "主要内容", "优先级"],
        [
            ("登录页", "账号、密码、验证码或基础安全校验", "P0"),
            ("首页仪表盘", "今日销售额、本月销售额、待收款、待付款、库存预警、热销商品", "P0"),
            ("客户管理", "客户列表、新增客户、编辑客户、客户交易记录", "P0"),
            ("供应商管理", "供应商列表、新增供应商、编辑供应商、采购记录", "P0"),
            ("商品管理", "商品编号、名称、规格、单位、成本价、销售价、分类", "P0"),
            ("仓库管理", "仓库列表、仓库状态、仓库商品库存", "P0"),
            ("销售订单", "订单列表、新建订单、审核、出库、退货、收款状态", "P0"),
            ("采购订单", "订单列表、新建订单、审核、入库、退货、付款状态", "P0"),
            ("库存查询", "商品库存、仓库库存、库存流水、库存预警", "P0"),
            ("财务简版", "应收款、应付款、收款记录、付款记录", "P1"),
            ("报表中心", "销售、采购、库存、利润、客户、商品排行", "P1"),
            ("系统设置", "用户、角色、权限、操作日志、基础参数", "P1"),
        ],
        [1800, 6000, 1560],
    )

    add_heading(doc, "六、PRD 需求文档应写清楚什么", 1)
    add_body_paragraph(doc, "每个功能都要写成开发能看懂、测试能验收、老板能判断范围的说明。")
    for item in [
        "功能名称：例如销售出库、采购入库、库存盘点。",
        "使用角色：例如销售、采购、仓库、财务、管理员。",
        "页面入口：用户从哪个菜单进入，是否需要权限。",
        "字段说明：每个字段的名称、类型、是否必填、默认值和校验规则。",
        "业务规则：库存不足能否出库，订单审核后能否修改，单据能否撤销。",
        "数据变化：提交后会新增哪些记录，库存、应收应付、流水如何变化。",
        "异常情况：重复提交、库存不足、价格为空、权限不足时如何提示。",
        "验收标准：测试人员如何判断这个功能算完成。",
    ]:
        add_bullet(doc, item)

    add_heading(doc, "七、数据库核心表建议", 1)
    add_matrix_table(
        doc,
        ["表类型", "建议数据表", "说明"],
        [
            ("权限类", "用户表、角色表、权限表、角色权限表", "管理登录、角色和功能权限。"),
            ("基础资料", "客户表、供应商表、商品表、商品分类表、仓库表、单位表", "保存业务主数据。"),
            ("销售类", "销售订单表、销售订单明细表、销售出库表、销售退货表", "记录客户订单和出库过程。"),
            ("采购类", "采购订单表、采购订单明细表、采购入库表、采购退货表", "记录采购订单和入库过程。"),
            ("库存类", "库存余额表、库存流水表、库存盘点表、库存调拨表", "记录库存现状和历史变化。"),
            ("财务类", "应收款表、应付款表、收款记录表、付款记录表", "支持业务财务闭环。"),
            ("审计类", "操作日志表、单据审核记录表", "追踪谁在什么时间做了什么操作。"),
        ],
        [1500, 4100, 3760],
    )

    add_heading(doc, "八、开发流程", 1)
    add_matrix_table(
        doc,
        ["阶段", "主要工作", "输出物"],
        [
            ("1. 需求调研", "访谈老板、销售、采购、仓库、财务，梳理当前业务痛点。", "需求清单、角色表、业务流程图"),
            ("2. 流程设计", "明确销售、采购、库存、财务的状态流转和单据关系。", "核心流程图、状态说明"),
            ("3. 原型设计", "画出页面结构、菜单、列表、表单、按钮和关键交互。", "低保真/高保真原型"),
            ("4. PRD 编写", "写清楚字段、规则、权限、异常、验收标准。", "PRD 产品需求文档"),
            ("5. 数据库设计", "设计主数据、单据、明细、流水、财务记录表。", "ER 图、数据字典"),
            ("6. 技术开发", "按登录权限、基础资料、库存、采购、销售、财务、报表顺序开发。", "前后端代码、接口文档"),
            ("7. 测试验收", "测试权限、库存变化、金额计算、流程状态、报表口径。", "测试用例、缺陷清单、验收报告"),
            ("8. 上线部署", "准备服务器、域名、数据库、备份、管理员账号和初始数据。", "线上系统、操作手册"),
            ("9. 迭代升级", "根据真实使用情况增加审批、打印、导入导出、扫码、移动端。", "版本计划、迭代记录"),
        ],
        [1500, 5000, 2860],
    )

    add_heading(doc, "九、推荐技术架构", 1)
    add_key_value_table(
        doc,
        [
            ("前端", "Vue 或 React。适合做后台管理系统，组件生态成熟。"),
            ("后端", "Java Spring Boot、Node.js 或 Python Django。小白团队建议选熟悉度最高的。"),
            ("数据库", "MySQL 或 PostgreSQL。ERP 数据关系强，必须使用关系型数据库。"),
            ("缓存", "Redis 可以后期加入，用于登录状态、热点数据、报表缓存。"),
            ("部署", "云服务器 + Docker。后续可增加自动备份和日志监控。"),
            ("接口", "REST API 起步即可。接口文档要写清楚入参、出参和错误码。"),
        ],
    )

    add_heading(doc, "十、阶段规划", 1)
    add_matrix_table(
        doc,
        ["阶段", "周期建议", "目标"],
        [
            ("第一阶段：基础版", "1 到 2 个月", "完成基础资料、采购入库、销售出库、库存查询，跑通核心业务闭环。"),
            ("第二阶段：管理版", "2 到 4 个月", "加入权限、报表、应收应付、库存预警和操作日志。"),
            ("第三阶段：增强版", "4 到 6 个月", "加入审批流、打印单据、批量导入导出、多仓库调拨、移动端。"),
            ("第四阶段：专业版", "6 个月以上", "加入生产管理、售后管理、成本核算、会计凭证、多组织管理。"),
        ],
        [2100, 1900, 5360],
    )

    add_heading(doc, "十一、测试验收重点", 1)
    for item in [
        "登录和权限：不同角色只能看到和操作自己权限范围内的功能。",
        "基础资料：客户、供应商、商品、仓库可以新增、编辑、停用，并有必要校验。",
        "采购入库：入库后库存必须增加，并生成可追踪的库存流水。",
        "销售出库：出库后库存必须减少，库存不足时必须有明确拦截或审批机制。",
        "财务数据：销售出库生成应收款，采购入库生成应付款，收付款记录能正确核销。",
        "报表口径：报表数据必须能和订单、库存、财务明细对得上。",
        "撤销与反审核：如果允许撤销，库存和财务数据必须同步回滚并留下日志。",
        "数据备份：上线前必须确认数据库备份和恢复方案。",
    ]:
        add_bullet(doc, item)

    add_heading(doc, "十二、小白最容易踩的坑", 1)
    add_matrix_table(
        doc,
        ["常见问题", "后果", "建议"],
        [
            ("一开始就做完整 ERP", "周期过长、成本失控、迟迟无法上线", "先做 MVP，真实使用后再扩展。"),
            ("没有流程就写代码", "页面做出来但业务跑不通", "先画流程，再画原型，再写 PRD。"),
            ("忽视库存流水", "库存错了不知道错在哪里", "每一次库存变化都必须记录来源和操作人。"),
            ("权限设计太粗", "数据泄露或误操作风险高", "按岗位拆角色，按功能和数据范围授权。"),
            ("报表口径不清楚", "老板看到的数据和业务明细对不上", "先定义统计口径，再做报表。"),
            ("没有备份机制", "数据丢失后无法恢复", "上线第一天就配置自动备份。"),
        ],
        [2500, 3300, 3560],
    )

    add_heading(doc, "十三、下一步行动清单", 1)
    add_callout(
        doc,
        "最小起步方案",
        "先做一个支持商品管理、客户管理、供应商管理、采购入库、销售出库、库存自动变化、应收应付和基础报表的轻量 ERP。",
    )
    for item in [
        "确定行业：贸易、零售、制造、仓储等行业的 ERP 差异很大。",
        "确定第一版模块：只保留客户、供应商、商品、采购、销售、库存、财务简版、报表。",
        "画出三条流程：采购怎么入库，销售怎么出库，钱如何记录。",
        "整理字段清单：每个页面需要哪些字段，哪些必填，哪些可以后期再做。",
        "找开发前先准备原型和 PRD：这样沟通成本会低很多，也更容易报价和排期。",
    ]:
        add_bullet(doc, item)

    doc.save(OUT)


if __name__ == "__main__":
    build_doc()
    print(OUT.resolve())
