from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


OUT = "docs/token中转平台商业方案.docx"


BLUE = RGBColor(46, 116, 181)
DARK_BLUE = RGBColor(31, 77, 120)
INK = RGBColor(35, 35, 35)
MUTED = RGBColor(95, 95, 95)
LIGHT_GRAY = "F2F4F7"
CALLOUT = "F4F6F9"
BORDER = "D9E2F3"


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_margins(cell, top=100, start=140, bottom=100, end=140):
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for m, v in [("top", top), ("start", start), ("bottom", bottom), ("end", end)]:
        node = tc_mar.find(qn(f"w:{m}"))
        if node is None:
            node = OxmlElement(f"w:{m}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(v))
        node.set(qn("w:type"), "dxa")


def set_table_width(table, widths):
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    table.autofit = False
    for row in table.rows:
        for idx, width in enumerate(widths):
            row.cells[idx].width = width
            tc_pr = row.cells[idx]._tc.get_or_add_tcPr()
            tc_w = tc_pr.find(qn("w:tcW"))
            if tc_w is None:
                tc_w = OxmlElement("w:tcW")
                tc_pr.append(tc_w)
            tc_w.set(qn("w:w"), str(int(width.inches * 1440)))
            tc_w.set(qn("w:type"), "dxa")


def set_table_borders(table, color="DADCE0", size="4"):
    tbl_pr = table._tbl.tblPr
    borders = tbl_pr.first_child_found_in("w:tblBorders")
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)
    for edge in ["top", "left", "bottom", "right", "insideH", "insideV"]:
        tag = f"w:{edge}"
        node = borders.find(qn(tag))
        if node is None:
            node = OxmlElement(tag)
            borders.append(node)
        node.set(qn("w:val"), "single")
        node.set(qn("w:sz"), size)
        node.set(qn("w:space"), "0")
        node.set(qn("w:color"), color)


def set_run(run, size=11, bold=False, color=INK):
    run.font.name = "Calibri"
    run._element.rPr.rFonts.set(qn("w:ascii"), "Calibri")
    run._element.rPr.rFonts.set(qn("w:hAnsi"), "Calibri")
    run.font.size = Pt(size)
    run.bold = bold
    run.font.color.rgb = color


def paragraph(text="", style=None, before=0, after=6, line=1.1, align=None):
    p = doc.add_paragraph(style=style)
    if text:
        r = p.add_run(text)
        set_run(r)
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = line
    if align is not None:
        p.alignment = align
    return p


def h1(text):
    p = paragraph(style="Heading 1", before=16, after=8)
    r = p.add_run(text)
    set_run(r, size=16, bold=True, color=BLUE)
    return p


def h2(text):
    p = paragraph(style="Heading 2", before=12, after=6)
    r = p.add_run(text)
    set_run(r, size=13, bold=True, color=BLUE)
    return p


def bullet(text):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.15
    r = p.add_run(text)
    set_run(r)
    return p


def numbered(text):
    p = doc.add_paragraph(style="List Number")
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.15
    r = p.add_run(text)
    set_run(r)
    return p


def add_callout(title, text):
    table = doc.add_table(rows=1, cols=1)
    set_table_borders(table, color=BORDER, size="6")
    cell = table.cell(0, 0)
    set_cell_shading(cell, CALLOUT)
    set_cell_margins(cell, top=140, start=180, bottom=140, end=180)
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(3)
    r = p.add_run(title)
    set_run(r, size=11.5, bold=True, color=DARK_BLUE)
    p2 = cell.add_paragraph()
    p2.paragraph_format.space_after = Pt(0)
    p2.paragraph_format.line_spacing = 1.12
    r2 = p2.add_run(text)
    set_run(r2, size=10.5, color=INK)
    paragraph("", after=2)


def add_table(headers, rows, widths):
    table = doc.add_table(rows=1, cols=len(headers))
    set_table_borders(table)
    hdr = table.rows[0].cells
    for i, head in enumerate(headers):
        set_cell_shading(hdr[i], LIGHT_GRAY)
        set_cell_margins(hdr[i])
        hdr[i].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = hdr[i].paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(head)
        set_run(r, size=10, bold=True, color=INK)
    for row in rows:
        cells = table.add_row().cells
        for i, value in enumerate(row):
            set_cell_margins(cells[i])
            cells[i].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cells[i].paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.08
            r = p.add_run(value)
            set_run(r, size=9.5, color=INK)
    set_table_width(table, widths)
    paragraph("", after=4)
    return table


doc = Document()
section = doc.sections[0]
section.top_margin = Inches(1)
section.bottom_margin = Inches(1)
section.left_margin = Inches(1)
section.right_margin = Inches(1)
section.header_distance = Inches(0.492)
section.footer_distance = Inches(0.492)

styles = doc.styles
styles["Normal"].font.name = "Calibri"
styles["Normal"].font.size = Pt(11)
styles["Normal"]._element.rPr.rFonts.set(qn("w:ascii"), "Calibri")
styles["Normal"]._element.rPr.rFonts.set(qn("w:hAnsi"), "Calibri")
for style_name in ["Heading 1", "Heading 2"]:
    styles[style_name].font.name = "Calibri"
    styles[style_name]._element.rPr.rFonts.set(qn("w:ascii"), "Calibri")
    styles[style_name]._element.rPr.rFonts.set(qn("w:hAnsi"), "Calibri")

header = section.header.paragraphs[0]
header.text = ""
hr = header.add_run("AI Token 中转平台商业方案：私有部署上游版")
set_run(hr, size=9, color=MUTED)
header.alignment = WD_ALIGN_PARAGRAPH.LEFT

footer = section.footer.paragraphs[0]
footer.alignment = WD_ALIGN_PARAGRAPH.RIGHT
fr = footer.add_run("内部讨论稿 | 2026-06-02")
set_run(fr, size=9, color=MUTED)

title = paragraph(before=12, after=4, align=WD_ALIGN_PARAGRAPH.LEFT)
tr = title.add_run("AI Token 中转平台商业方案：私有部署上游版")
set_run(tr, size=24, bold=True, color=RGBColor(0, 0, 0))
subtitle = paragraph(after=16)
sr = subtitle.add_run("以私有部署供应商和专属资源池为核心的 API 聚合、计费与商业化设计")
set_run(sr, size=13, color=MUTED)

meta = [
    ("定位", "以私有部署/专属资源池上游为核心的合规 API 聚合平台"),
    ("技术底座", "优先基于 New API 二次开发；企业网关能力可参考 LiteLLM Proxy"),
    ("核心收入", "私有部署成本差、Token 差价、月度订阅、企业管理费、私有化交付服务费"),
    ("版本日期", "2026-06-02"),
]
add_table(["项目", "内容"], meta, [Inches(1.3), Inches(5.0)])

add_callout(
    "核心判断",
    "本项目不应把官方 API 当作主供货渠道。更合理的结构是：以私有部署模型供应商、云厂商专属资源池、GPU 推理托管为主供应，官方 API 或聚合商只作为价格锚点和补充渠道。这样才有议价空间、毛利空间和企业客户交付空间。"
)

h1("1. 项目定位")
paragraph("平台建议定位为“面向开发者、团队和企业的一站式 AI API 网关”，但供货重点从官方 API 转向私有部署上游。用户仍通过一个 API Key 使用多模型，平台在背后完成模型路由、余额扣费、调用限额、失败切换和成本控制。")
bullet("供货主线：优先接入有私有部署、专属实例、包量采购或代理价能力的上游供应商。")
bullet("产品主线：兼容 OpenAI SDK、Claude Code、Codex、Cursor、Cherry Studio 等常见开发工具。")
bullet("企业主线：提供成员 Key、项目预算、审计日志、专属路由、对公付款、发票和私有化部署。")
bullet("补充渠道：官方 API、云厂商按量 API 或聚合商仅用于补模型、补稳定性、做价格锚点。")

h1("2. 技术底座选择")
add_table(
    ["项目", "建议", "说明"],
    [
        ("New API", "首选", "支持多模型聚合、分发、计费、支付、令牌管理和渠道倍率，适合快速做商业化 MVP；可把私有部署模型包装成 OpenAI 兼容接口。"),
        ("One API", "备选", "国内生态成熟，适合做基础转发、配额、渠道管理，但商业化扩展仍需补充。"),
        ("LiteLLM Proxy", "企业网关可选", "强在虚拟 Key、预算、限流、团队管理和模型网关能力；适合连接私有模型、云厂商模型和自建推理服务。"),
        ("推理服务层", "按需自建", "当上游提供裸模型或 GPU 资源时，需要 vLLM、SGLang、TGI 等推理服务，将模型统一暴露为 API。"),
    ],
    [Inches(1.25), Inches(1.2), Inches(3.85)],
)
paragraph("建议第一版基于 New API 改造，保留其渠道、倍率、令牌和支付能力。上游若已提供 OpenAI 兼容接口，可直接接入；上游若只提供模型实例或 GPU 资源，则在中间增加推理服务层，再接入 New API。")

h1("3. 市面计费模式观察")
add_table(
    ["模式", "常见做法", "对本项目的启发"],
    [
        ("按量充值", "用户预充值余额，按模型倍率扣费，余额长期有效。", "最容易落地，和 New API 的倍率/余额体系匹配。"),
        ("低价折扣", "部分站点宣传官方价折扣，依赖缓存、路由或特殊供应链。", "可用于引流，但不能在成本不可验证时承诺长期低价。"),
        ("倍率模型", "充值倍率叠加模型倍率，最终决定真实扣费。", "规则灵活，但前台必须解释清楚，避免用户认为计费不透明。"),
        ("月度套餐", "月费包含一定额度，超额后按量或自动停用。", "有利于现金流，但必须设置并发、每日限额和高价模型开关。"),
        ("企业订阅", "成员管理、预算控制、审计日志、SLA、发票和专属客服。", "利润率最高，应作为中长期主线。"),
    ],
    [Inches(1.1), Inches(2.6), Inches(2.6)],
)
paragraph("对本项目而言，公开官方价格主要用于定价参考，不应成为主要成本基础。真正需要谈的是上游的包量价、专属实例价、并发/QPS 价、GPU 包月价和白标代理价。")

h1("4. 推荐营销与计费规则")
h2("4.1 按量充值")
paragraph("按量充值建议作为主力产品，但计费基础应从“官方价倍率”改为“上游成本池 + 目标毛利率”。官方价格只做市场锚点，真正的利润来自私有部署实例、包量采购和专属资源池的成本差。")
add_table(
    ["计费基础", "适用场景", "定价方式"],
    [
        ("私有部署模型", "自有或上游专属实例", "按 GPU/实例月成本折算 token 成本，再加 30%-80% 毛利。"),
        ("包量采购 API", "上游按月给固定 token 包或 QPS 包", "按已采购包量测算单位成本，前台按人民币/百万 token 售卖。"),
        ("云厂商官方模型", "企业合规和备用渠道", "以云厂商公开价或合同价为成本，加 15%-40% 服务费。"),
        ("海外官方/聚合渠道", "补模型覆盖和高端能力", "作为补充渠道，按真实成本加 20%-60% 服务费，不作为低价主推。"),
    ],
    [Inches(1.5), Inches(1.7), Inches(3.1)],
)
add_table(
    ["模型类型", "目标毛利", "策略说明"],
    [
        ("私有部署国产模型", "40%-80%", "作为主推模型池，用 DeepSeek、Qwen、GLM、Yi 等模型承接大部分调用。"),
        ("专属实例/高并发模型", "30%-60%", "面向团队和企业，按并发、QPS、稳定性和 SLA 收费。"),
        ("云厂商模型", "15%-40%", "作为合规备用和企业客户选择，不主打极低价。"),
        ("海外高端模型", "20%-60%", "用于补充 Claude/GPT/Gemini 能力，默认更高价格和更严限额。"),
    ],
    [Inches(1.8), Inches(1.3), Inches(3.2)],
)
add_table(
    ["充值档位", "到账/权益", "备注"],
    [
        ("体验 ¥9.9", "¥10.9 余额", "限新用户一次，用于验证可用性。"),
        ("轻量 ¥49", "¥52 余额", "个人开发者入门档。"),
        ("标准 ¥199", "¥219 余额", "主推档，适合开发工具和轻量团队调用。"),
        ("高级 ¥999", "¥1149 余额", "小团队或高频用户，优先路由私有部署模型。"),
        ("企业预存 ¥5000+", "协商赠送", "可约定专属模型池、对公、发票、额度预警。"),
    ],
    [Inches(1.5), Inches(1.5), Inches(3.3)],
)

h2("4.2 月度套餐")
add_table(
    ["套餐", "月费", "含额度", "目标用户", "限制"],
    [
        ("Starter", "¥39/月", "¥45", "个人轻度", "低并发，适合试用。"),
        ("Pro", "¥99/月", "¥120", "个人开发者", "中并发，支持主流编码工具。"),
        ("Team", "¥299/月", "¥380", "3-5 人团队", "成员 Key、项目预算、日志导出。"),
        ("Studio", "¥899/月", "¥1200", "工作室", "更高并发、专属路由、客服优先级。"),
    ],
    [Inches(1.1), Inches(0.9), Inches(0.8), Inches(1.35), Inches(2.15)],
)
paragraph("月包必须避免“无限量”承诺。建议设置每日软限额、单请求最大输出 token、高价模型独立开关、余额不足自动停用或降级。")
paragraph("月包中的“含额度”优先消耗私有部署模型池；如果用户调用海外高端模型或云厂商高价模型，按更高倍率或单独余额扣费，避免低价套餐被高成本模型击穿。")

h2("4.3 企业订阅")
add_table(
    ["套餐", "建议价格", "核心权益"],
    [
        ("企业基础版", "¥1999/月起", "10 个成员、统一账单、预算控制、日志导出、对公付款。"),
        ("企业专业版", "¥5999/月起", "50 个成员、专属模型路由、SLA、发票、专属客服。"),
        ("专属资源池版", "¥1万/月起", "为客户预留 QPS、并发或模型实例，适合高频团队。"),
        ("私有部署版", "¥2万-10万/年", "部署 New API/网关/推理服务，客户可自带 GPU、云资源或上游供应商。"),
    ],
    [Inches(1.4), Inches(1.25), Inches(3.65)],
)

h1("5. 上游供应商与合作方式")
add_table(
    ["上游类型", "合作方式", "收费/合作要点", "建议"],
    [
        ("私有部署模型供应商", "租用专属模型实例、API 专线、包量采购或白标代理", "按实例月费、token 包量、QPS/并发包或阶梯批发价收费；可谈 SLA、发票、技术支持。", "主供应方向，优先找能提供 OpenAI 兼容接口和成本明细的供应商。"),
        ("GPU/推理托管服务商", "租 GPU 或购买托管推理服务", "按 GPU 包月、显存规格、并发、模型大小和部署服务收费。", "适合做自有成本池，但需要压测、运维和模型优化能力。"),
        ("云厂商模型平台", "企业账号、云市场、代理商或包量合同", "按 token、并发、调用量或云资源计费；通常可开票、可签合同。", "适合作为企业合规渠道和备用供应。"),
        ("国内模型官方/代理商", "官方 API、代理价、渠道分销、联合销售", "可谈批量折扣、渠道返佣、企业交付分润。", "优先谈 DeepSeek、Qwen、GLM、Moonshot、MiniMax 等生态供应。"),
        ("海外官方 API", "官网注册、企业销售或云平台接入", "按 token 计费，转售和地区限制需逐条确认。", "只做补充和价格锚点，不建议作为主供货。"),
        ("聚合型上游", "批量充值、代理价、白标接口", "启动最快，但供应链、稳定性、合规和毛利都需要核查。", "可用于 MVP 补模型覆盖，但必须保留替换能力。"),
    ],
    [Inches(1.25), Inches(1.25), Inches(2.2), Inches(1.6)],
)
paragraph("供应商合作谈判应重点确认：是否允许 API 转售或白标、是否提供专属资源池、是否可开具发票、是否有包量折扣、是否提供 SLA、是否允许缓存、是否支持企业合同、是否可获得更高 TPM/RPM/QPS 配额、是否提供 OpenAI 兼容接口、是否可查看成本和调用明细。")

h2("5.1 推荐优先洽谈对象")
add_table(
    ["优先级", "对象", "洽谈目标"],
    [
        ("第一优先", "有私有部署能力的模型服务商", "拿到专属实例或批发 token 包，形成自己的低成本模型池。"),
        ("第二优先", "国内云厂商/模型平台代理商", "拿企业合同、发票、合规背书和一定阶梯折扣。"),
        ("第三优先", "GPU 托管和推理服务商", "用于自建 Qwen/DeepSeek/GLM 等模型池，降低长期边际成本。"),
        ("第四优先", "海外模型官方或聚合商", "补 Claude/GPT/Gemini 能力，不承担主毛利任务。"),
    ],
    [Inches(1.0), Inches(2.0), Inches(3.3)],
)

h2("5.2 供应商询价清单")
for item in [
    "是否支持 OpenAI 兼容接口，以及是否能接入 New API / LiteLLM。",
    "支持哪些模型、上下文长度、输入输出价格、是否有缓存价格。",
    "按 token、QPS、并发、实例、GPU 包月分别怎么报价。",
    "最低采购量、阶梯折扣、预付款要求、合同周期和退款规则。",
    "是否允许二次分发、白标、企业客户转售和私有化交付。",
    "是否可开票、是否支持对公、是否提供 SLA 和故障赔付。",
    "日志是否可导出，是否能提供真实调用量和成本明细。",
]:
    bullet(item)

h1("6. MVP 实施路径")
for item in [
    "第 1 阶段：先谈 2-3 家私有部署或专属资源池上游，拿到报价、模型清单、接口文档、转售许可和测试额度。",
    "第 2 阶段：部署 New API，优先接入私有部署模型池；补充 1-2 个云厂商或聚合渠道做备用。",
    "第 3 阶段：完成余额、成本池、毛利率、模型分组、限额、日志和基础支付，确保每个模型能看清实际成本。",
    "第 4 阶段：上线前台购买页、套餐页、用户中心、消费明细、余额预警和高价模型确认。",
    "第 5 阶段：推出 Team/企业套餐，支持成员 Key、项目预算、限额、日志导出、对公付款和发票。",
    "第 6 阶段：根据调用量决定是否自建 GPU 推理池，逐步把高频国产模型迁移到自有成本池。",
]:
    numbered(item)

h1("7. 风险控制")
add_table(
    ["风险", "控制措施"],
    [
        ("上游虚假低价", "要求测试额度、调用明细、合同条款和发票能力；不要只看口头报价。"),
        ("私有部署性能不稳", "上线前压测首 token 延迟、吞吐、并发、长上下文和流式输出稳定性。"),
        ("上游断供", "至少配置 2-3 个备用渠道；私有模型池、云厂商和聚合渠道分层兜底。"),
        ("用户爆账", "余额预扣、单请求上限、每日软限额、流式输出结算保护。"),
        ("滥用和违规内容", "实名/风控分层、敏感模型开关、服务条款、异常调用拦截。"),
        ("计费纠纷", "保留 token 级日志，展示人民币预估单价、请求时间、模型、输入输出量。"),
        ("低价宣传亏损", "只对私有部署成本已核算的模型做折扣，不承诺长期全模型低价。"),
        ("合规和隐私", "明确数据处理条款；企业客户可选专属资源池、私有部署或客户自带上游。"),
    ],
    [Inches(1.55), Inches(4.75)],
)

h1("8. 建议启动方案")
add_callout(
    "首版定位",
    "先把供应链跑通，再做规模化营销。首版应基于 New API 做 MVP，主打“私有部署模型池 + 多模型统一 API + 成本透明可控”。按量充值和 Pro/Team 套餐先上线，企业专属资源池通过人工销售承接。"
)
bullet("首月目标：跑通 2 家私有部署上游、1 个备用云厂商渠道、100 个付费用户，日调用成本误差小于 1%。")
bullet("主推话术：一个 Key 接入多模型，优先走稳定私有模型池，余额透明可控，适合 Claude Code / Codex / Cursor 等开发工具。")
bullet("最低可行收入结构：私有模型池成本差 + 按量充值毛利 + 月包现金流 + 企业专属资源池服务费。")

h1("9. 公开资料来源")
sources = [
    ("New API", "https://github.com/QuantumNous/new-api；https://hub.docker.com/r/calciumion/new-api"),
    ("One API", "https://aicoolies.com/tools/one-api"),
    ("LiteLLM Proxy", "https://bbdsoftware.github.io/litellm-operator/1.0.7/user-guide/virtual-keys/"),
    ("vLLM", "https://github.com/vllm-project/vllm；适合高吞吐 LLM 推理服务。"),
    ("SGLang", "https://github.com/sgl-project/sglang；适合模型服务和推理优化。"),
    ("TGI", "https://github.com/huggingface/text-generation-inference；Hugging Face 文本生成推理服务。"),
    ("OpenAI API Pricing", "https://openai.com/api/pricing/"),
    ("Anthropic Pricing", "https://platform.claude.com/docs/en/about-claude/pricing"),
    ("Google Gemini API Pricing", "https://ai.google.dev/gemini-api/docs/pricing"),
    ("Google Vertex AI Pricing", "https://cloud.google.com/vertex-ai/generative-ai/pricing"),
    ("Azure OpenAI Pricing", "https://azure.microsoft.com/en-us/pricing/details/azure-openai/"),
    ("Amazon Bedrock Pricing", "https://docs.aws.amazon.com/bedrock/latest/userguide/bedrock-pricing.html"),
    ("OpenRouter Pricing", "https://openrouter.ai/pricing"),
    ("市面中转站观察", "PPToken、CoderPlan、Help AIO 等公开页面，仅作为商业模式观察，不代表推荐其供应链方式。"),
    ("说明", "官方 API 资料在本方案中主要作为价格锚点和补充渠道参考，主供应应以私有部署、专属资源池、云厂商包量和 GPU 推理托管为核心。"),
]
add_table(["资料", "链接/说明"], sources, [Inches(1.7), Inches(4.6)])

doc.save(OUT)
print(OUT)
