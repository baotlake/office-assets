"""Six more Word templates, on the helpers of words.py."""
from docx.enum.table import WD_ROW_HEIGHT_RULE
from docx.enum.text import WD_ALIGN_PARAGRAPH as A
from docx.shared import Cm, Pt

from common import INK, LINE, MUTED, pick
from words import Doc, node

WHITE = "FFFFFF"


def cover_letter(lang):
    p = lambda en, zh: pick(lang, en, zh)
    d = Doc(lang, "cover-letter", p("Cover letter", "求职信"), "0F8B8D", side=2.3, top=2, bottom=1.8, body=10.5)
    d.style("Normal", 10.5, INK, after=9, line=1.35)
    d.text(p("Alex Morgan", "林知远"), "Title")
    d.text(p("Product Manager", "产品经理"), "Subtitle", after=3)
    d.rule(d.text(p("alex.morgan@example.com   |   +1 555 010 0199   |   Seattle, WA", "linzhiyuan@example.com   |   138 0000 0000   |   上海"), size=9, color=MUTED, after=18), "0F8B8D", size=12, space=10)
    d.text(p("15 January 2027", "2027 年 1 月 15 日"), color=MUTED, after=12)
    d.text(p("Hiring Manager\nNorthwind Software\n123 Market Street, Seattle, WA 98101", "招聘负责人\n示例科技有限公司\n上海市示例路 123 号"), after=14)
    d.text(p("Re: Senior Product Manager", "应聘职位：高级产品经理"), bold=True, color="0F8B8D", after=10)
    for line in p(
        ["Dear Hiring Manager,",
         "Your team is rebuilding the way small shops take orders. I have spent the last eight years on exactly that kind of problem, and I would like to help you solve it.",
         "At Contoso Retail I launched a mobile checkout that cut abandoned carts by 18%. Since 2022 I have led a team of nine at my current company. We raised new-customer activation from 41% to 63% in two quarters by talking to users every week and shipping in small steps.",
         "Three things I would bring to your team:"],
        ["尊敬的招聘负责人：",
         "您好！贵公司正在重新设计小商家的接单方式，而这正是我过去八年一直在做的事。希望能有机会加入，与团队一起把它做好。",
         "在上一家公司，我负责上线移动端结算流程，购物车放弃率下降 18%。2022 年至今，我带领 9 人团队，坚持每周访谈用户、小步快跑，两个季度内将新用户激活率从 41% 提升到 63%。",
         "我能为团队带来："]):
        d.text(line)
    d.style("List Bullet", 10.5, INK, after=5, line=1.3)
    for line in p(["Clear priorities, backed by customer interviews and data", "Calm delivery across design, engineering and sales", "Plain writing, so that decisions are easy to follow"],
                  ["以用户访谈和数据为依据的清晰优先级", "在设计、研发与销售之间稳定推进的能力", "简洁明了的文字表达，让决策有据可查"]):
        d.text(line, "List Bullet")
    d.text(p("I would be glad to talk about how this fits your plans for the year. Thank you for your time.", "期待有机会当面交流，进一步了解贵公司今年的规划。感谢您抽出时间阅读。"), before=8)
    d.text(p("Sincerely,", "此致\n敬礼"), after=26)
    d.text(p("Alex Morgan", "林知远"), bold=True)
    d.save()


def modern_resume(lang):
    p = lambda en, zh: pick(lang, en, zh)
    side, accent = "22304A", "C8553D"
    d = Doc(lang, "resume-modern", p("Resume", "个人简历"), accent, side=0, top=0, bottom=0)
    d.page.header_distance = d.page.footer_distance = Cm(0)
    t = d.table(1, (7, None))
    row = t.rows[0]
    # The last paragraph after the table needs a little room
    row.height, row.height_rule = d.page.page_height - Cm(.25), WD_ROW_HEIGHT_RULE.EXACTLY
    a, b = row.cells
    d.shade(a, side)
    # No padding above: programs disagree on whether it counts in the row's height
    d.pad(a, 0, 1.0, 0, .8)
    d.pad(b, 0, 1.1, 0, 1.3)
    d.fill(a.paragraphs[0], p("Jordan\nLee", "周\u3000航"), 28, WHITE, True, before=45, after=4)
    d.text(p("UX Designer", "交互设计师"), size=13, color="F0B7A4", bold=True, after=14, where=a)

    def label(text):
        d.rule(d.text(text, size=11, color=WHITE, bold=True, before=14, after=7, where=a), "5B6B8A", size=6)

    light = "D5DCE8"
    label(p("Contact", "联系方式"))
    for line in p(["jordan.lee@example.com", "+1 555 010 0142", "Portland, OR", "example.com/jordan"], ["zhouhang@example.com", "139 0000 0000", "杭州", "example.com/zhouhang"]):
        d.text(line, size=9.5, color=light, where=a, after=4)
    label(p("Skills", "专业技能"))
    for name, level in p([("User research", 5), ("Prototyping", 5), ("Design systems", 4), ("Accessibility", 4), ("HTML and CSS", 3)], [("用户研究", 5), ("原型设计", 5), ("设计系统", 4), ("无障碍设计", 4), ("HTML / CSS", 3)]):
        q = d.right_tab(d.text(name + "\t", size=9.5, color=light, where=a, after=5), Cm(5.2))
        d.fill(q, "●" * level, 8, "F0B7A4")
        d.fill(q, "●" * (5 - level), 8, "4A5A78")
    label(p("Languages", "语言"))
    for line in p(["English, native", "Korean, fluent", "French, basic"], ["普通话，母语", "英语，CET-6", "日语，N3"]):
        d.text(line, size=9.5, color=light, where=a, after=4)
    label(p("Certificates", "证书"))
    for line in p(["Accessibility Specialist, 2025", "Service Design, 2023"], ["无障碍设计认证，2025", "服务设计认证，2023"]):
        d.text(line, size=9.5, color=light, where=a, after=4)

    def head(text, first=False):
        q = b.paragraphs[0] if first else b.add_paragraph()
        d.rule(d.fill(q, text, 14, accent, True, before=45 if first else 13, after=7), LINE, size=6)

    def job(title, place, dates, points):
        q = d.right_tab(d.text(title, size=11, bold=True, where=b, before=5, after=0), Cm(12.1) if lang == "en" else Cm(11.5))
        d.fill(q, "\t" + dates, 9, MUTED, False)
        d.text(place, size=9.5, color=accent, bold=True, where=b, after=3)
        for point in points:
            d.text(point, "List Bullet", where=b)

    head(p("About me", "个人简介"), True)
    d.text(p("Designer with 7 years of experience in health and public services. I make complicated forms feel short and clear, and I test with real people before anything is built.", "7 年医疗与公共服务领域设计经验。擅长把复杂的表单变得简短清晰，并在开发之前与真实用户反复验证。"), where=b)
    head(p("Experience", "工作经历"))
    for item in p(
        [("Senior UX Designer", "Fabrikam Health", "2022 – Present", ["Redesigned patient registration; time to complete fell from 11 to 4 minutes.", "Built the design system used by six product teams.", "Mentor two junior designers."]),
         ("UX Designer", "City of Portland", "2019 – 2022", ["Moved 40 paper forms online, with 92% finished without help.", "Ran monthly tests with residents, including screen reader users."]),
         ("Junior Designer", "Studio Example", "2017 – 2019", ["Delivered websites and icons for 20 local clients."])],
        [("高级交互设计师", "示例健康科技", "2022.04 – 至今", ["重新设计就诊登记流程，填写时间由 11 分钟缩短到 4 分钟。", "搭建设计系统，供六个产品团队使用。", "指导两名初级设计师。"]),
         ("交互设计师", "示例政务服务中心", "2019.06 – 2022.03", ["将 40 份纸质表格搬到线上，92% 的用户可独立完成。", "每月组织市民测试，覆盖读屏软件用户。"]),
         ("初级设计师", "示例设计工作室", "2017.07 – 2019.05", ["为 20 家本地客户完成网站与图标设计。"])]):
        job(*item)
    head(p("Education", "教育背景"))
    job(p("B.A. Interaction Design", "工业设计  本科"), p("Example College of Art", "示例美术学院"), p("2013 – 2017", "2013.09 – 2017.06"), [])
    head(p("Selected projects", "代表项目"))
    for line in p(["Appointment reminders in nine languages for a clinic network", "Open-source icon set for public signs, used in four cities"], ["为连锁诊所设计支持九种语言的预约提醒", "公共标识开源图标库，已在四个城市使用"]):
        d.text(line, "List Bullet", where=b)
    d.doc.add_paragraph().paragraph_format.space_after = Pt(0)
    last = d.doc.paragraphs[-1]
    last.paragraph_format.line_spacing = Pt(1)
    d.fill(last, "", 1)
    d.save()


def proposal(lang):
    p = lambda en, zh: pick(lang, en, zh)
    accent, deep = "B8442B", "2B2A33"
    d = Doc(lang, "project-proposal", p("Project proposal", "项目方案书"), accent, side=2.4, top=2.2, bottom=2)
    d.style("Normal", 10.5, INK, after=7, line=p(1.35, 1.15))
    d.style("Heading 1", 19, deep, bold=True, before=p(18, 12), after=p(8, 5))
    d.style("Heading 2", 12.5, accent, bold=True, before=10, after=4)
    d.style("List Bullet", 10.5, INK, after=p(5, 3), line=p(1.3, 1.15))
    d.page.different_first_page_header_footer = True
    d.page_number(p("Project proposal", "项目方案书"))
    cover = d.table(1, (None,))
    cell = cover.cell(0, 0)
    d.shade(cell, deep)
    d.pad(cell, 1.6, 1.5, 1.4, 1.5)
    cover.rows[0].height = Cm(17.5)
    d.fill(cell.paragraphs[0], p("PROPOSAL", "项目方案"), 11, "F0B7A4", True, after=90)
    d.text(p("New Online Store\nfor Your Client", "客户名称\n线上商城建设方案"), size=32, color=WHITE, bold=True, after=14, where=cell).paragraph_format.line_spacing = 1.1
    d.text(p("A store that loads fast, sells on every screen and is easy to run", "打开更快、各种屏幕都好用、日常维护更省心"), size=13, color="D9D6DE", where=cell)
    d.text("", after=14)
    info = d.table(2, (None, 5.4, 5.4))
    for i, (name, value) in enumerate(p((("Prepared for", "Client Name"), ("Prepared by", "Your Company"), ("Date", "15 January 2027")), (("呈送", "客户名称"), ("编制", "您的公司名称"), ("日期", "2027 年 1 月 15 日")))):
        d.fill(info.cell(0, i).paragraphs[0], name, 9, MUTED, after=0)
        d.fill(info.cell(1, i).paragraphs[0], value, 11.5, None, True)

    h = d.doc.add_heading(p("1. Summary", "一、方案概要"), 1)
    h.paragraph_format.page_break_before = True
    d.text(p("Your present store was built in 2016. Pages take six seconds to load on a phone, and every price change needs a developer. We propose a new store that opens in under two seconds and that your own team can update.", "贵公司现有商城建于 2016 年，手机端打开需要 6 秒，每次调价都要开发人员处理。我们建议建设一个新商城：2 秒内打开，日常更新由贵公司团队自行完成。"))
    d.text(p("The work takes 14 weeks and costs $48,000. You approve each stage before the next begins.", "项目周期 14 周，总费用 28 万元。每个阶段经贵方确认后再进入下一阶段。"))
    d.doc.add_heading(p("2. Goals", "二、项目目标"), 1)
    for line in p(["Pages open in under two seconds on a mobile network", "At least 25% more completed orders within six months", "Prices, pictures and offers changed in minutes, without a developer"], ["移动网络下页面 2 秒内打开", "上线半年内完成订单数至少提升 25%", "调价、换图、上活动几分钟完成，无需开发人员"]):
        d.text(line, "List Bullet")
    d.doc.add_heading(p("3. What we will deliver", "三、交付内容"), 1)
    for title, body in p(
        [("Design", "Page designs for phone and computer, tested with ten of your customers."), ("Store", "Catalogue, search, basket, payment and order tracking, linked to your stock system."), ("Move", "All products, customers and past orders brought over and checked."), ("Training", "Two half-day sessions and a short handbook for your team.")],
        [("设计", "手机端与电脑端页面设计，并邀请 10 位真实顾客测试。"), ("商城", "商品目录、搜索、购物车、支付与订单跟踪，并与现有库存系统对接。"), ("数据迁移", "迁移并核对全部商品、客户与历史订单。"), ("培训", "两次半天培训，并提供一份简明操作手册。")]):
        d.doc.add_heading(title, 2)
        d.text(body)
    h = d.doc.add_heading(p("4. Timeline", "四、时间安排"), 1)
    h.paragraph_format.page_break_before = True
    d.grid(*p((("Stage", "Weeks", "Result you approve"), [("Discovery", "1 – 2", "Agreed list of features"), ("Design", "3 – 5", "Clickable design of all pages"), ("Build", "6 – 11", "Working store with test data"), ("Move and test", "12 – 13", "Your data, checked by your team"), ("Launch", "14", "Store open to customers")]),
              (("阶段", "周次", "需贵方确认的成果"), [("需求调研", "第 1 – 2 周", "功能清单"), ("设计", "第 3 – 5 周", "全部页面的可点击原型"), ("开发", "第 6 – 11 周", "使用测试数据的可用商城"), ("迁移与测试", "第 12 – 13 周", "贵方核对后的正式数据"), ("上线", "第 14 周", "商城对顾客开放")])), (4.2, 3.6, None), deep)
    d.doc.add_heading(p("5. Price", "五、费用预算"), 1)
    t = d.grid(*p((("Item", "Price"), [("Discovery and design", "$13,000"), ("Store and stock link", "$24,500"), ("Data move and testing", "$7,000"), ("Training and handbook", "$3,500"), ("Total, without tax", "$48,000")]),
                  (("项目", "金额"), [("需求调研与设计", "¥75,000"), ("商城开发与库存对接", "¥145,000"), ("数据迁移与测试", "¥40,000"), ("培训与操作手册", "¥20,000"), ("合计（未含税）", "¥280,000")])), (None, 4.5), deep, aligns=(A.LEFT, A.RIGHT))
    for cell in t.rows[-1].cells:
        for run in cell.paragraphs[0].runs:
            run.bold, run.font.size = True, Pt(11)
    d.text(p("Payment: 30% at the start, 40% when the design is approved, 30% at launch. This offer is valid for 30 days.", "付款方式：启动时支付 30%，设计确认后支付 40%，上线后支付 30%。本报价 30 天内有效。"), before=8)
    d.doc.add_heading(p("6. Why us", "六、为什么选择我们"), 1)
    for line in p(["23 stores delivered since 2018, all still running", "One project manager from the first meeting to the launch", "Three months of free support after launch"], ["2018 年以来交付 23 个商城，全部仍在运行", "从首次会议到上线，由同一位项目经理负责", "上线后提供三个月免费支持"]):
        d.text(line, "List Bullet")
    d.doc.add_heading(p("7. Next step", "七、下一步"), 1)
    d.text(p("If you agree, sign below and we start within a week.", "如贵方同意本方案，请在下方签字，我们将在一周内启动。"), after=p(26, 10))
    sign = d.table(2, (6.6, None, 6.6))
    for c, (top, name) in zip((0, 2), p((("Client Name", "Name, date and signature"), ("Your Company", "Name, date and signature")), (("客户名称", "签字 / 盖章 / 日期"), ("您的公司名称", "签字 / 盖章 / 日期")))):
        d.fill(sign.cell(0, c).paragraphs[0], top, 10.5, None, True, after=p(34, 18))
        d.edge(sign.cell(0, c), MUTED)
        d.fill(sign.cell(1, c).paragraphs[0], name, 9, MUTED, before=3)
    d.save()


def weekly_report(lang):
    p = lambda en, zh: pick(lang, en, zh)
    accent = "2F5FC4"
    d = Doc(lang, "weekly-report", p("Weekly report", "工作周报"), accent, side=2, top=1.6)
    d.style("Heading 1", 13, accent, bold=True, before=15, after=7)
    top = d.table(1, (None, 7))
    for cell in top.rows[0].cells:
        d.shade(cell, accent)
    d.pad(top.cell(0, 0), .5, .6, .5, .2)
    d.pad(top.cell(0, 1), .5, .2, .5, .6)
    d.fill(top.cell(0, 0).paragraphs[0], p("Weekly Report", "工作周报"), 22, WHITE, True, after=0)
    d.fill(top.cell(0, 1).paragraphs[0], p("Week 3, 18 – 22 January 2027", "第 3 周   2027.01.18 – 01.22"), 10, WHITE, align=A.RIGHT, before=9, after=0)
    info = d.table(1, (5.6, 5.6, None))
    for cell, (name, value) in zip(info.rows[0].cells, p((("Name", "Your Name"), ("Team", "Product"), ("Sent to", "Manager's Name")), (("姓名", "您的姓名"), ("部门", "产品部"), ("汇报对象", "主管姓名")))):
        d.pad(cell, .25, .2, .1, .1)
        d.fill(cell.paragraphs[0], name + "   ", 9, MUTED)
        d.fill(cell.paragraphs[0], value, 10, None, True)
    d.doc.add_heading(p("This week in one line", "本周一句话总结"), 1)
    box = d.table(1, (None,)).cell(0, 0)
    d.shade(box, "EEF3FD")
    d.edge(box, accent, 24, ("left",))
    d.pad(box, .3, .45, .3, .4)
    d.fill(box.paragraphs[0], p("The new order page is live for 20% of customers, and early numbers look good.", "新版下单页已向 20% 的客户开放，初步数据表现良好。"), 11.5, None, True, after=0)
    d.doc.add_heading(p("Done", "本周完成"), 1)
    d.grid(*p((("Task", "Result", "Status"), [("Order page, first release", "Live for 20% of customers", "Done"), ("Interviews with shop owners", "6 of 6 held, notes shared", "Done"), ("Price list clean-up", "310 of 420 items checked", "74%"), ("Support guide", "Draft with the service team", "In review")]),
              (("任务", "成果", "状态"), [("新版下单页首次发布", "已向 20% 客户开放", "已完成"), ("店主访谈", "6 场全部完成，纪要已分享", "已完成"), ("价格表整理", "420 项中已核对 310 项", "74%"), ("客服指南", "初稿已交客服团队", "审核中")])), (6, None, 2.8), accent, aligns=(A.LEFT, A.LEFT, A.CENTER))
    d.doc.add_heading(p("Numbers", "关键数据"), 1)
    d.grid(*p((("Measure", "Last week", "This week", "Change"), [("Orders a day", "412", "438", "+6.3%"), ("Completed checkouts", "61%", "66%", "+5 points"), ("Support requests", "97", "88", "−9.3%")]),
              (("指标", "上周", "本周", "变化"), [("日均订单", "412", "438", "+6.3%"), ("结算完成率", "61%", "66%", "+5 个百分点"), ("客服咨询量", "97", "88", "−9.3%")])), (None, 3.6, 3.6, 3.6), accent, aligns=(A.LEFT, A.CENTER, A.CENTER, A.CENTER))
    d.doc.add_heading(p("Problems and help needed", "问题与需要的支持"), 1)
    for line in p(["Test phones arrive on Wednesday instead of Monday. Two checks move to next week.", "I need a decision on the delivery fee text by Tuesday."], ["测试手机周三才能到货，两项检查顺延到下周。", "配送费说明文案需要在周二前确认。"]):
        d.text(line, "List Bullet")
    d.doc.add_heading(p("Plan for next week", "下周计划"), 1)
    for line in p(["Open the order page to all customers", "Finish the remaining 110 price checks", "Publish the support guide"], ["新版下单页向全部客户开放", "完成剩余 110 项价格核对", "发布客服指南"]):
        d.text(line, "List Number")
    d.save()


def procedure(lang):
    p = lambda en, zh: pick(lang, en, zh)
    accent, soft = "1F6F54", "EBF4F0"
    d = Doc(lang, "operating-procedure", p("Standard operating procedure", "标准作业流程（SOP）"), accent, side=2, top=1.8, bottom=1.8)
    d.style("Heading 1", 13, accent, bold=True, before=14, after=6)
    d.style("Normal", 10, INK, after=4, line=1.25)
    d.page_number(p("SOP-001   |   Version 1.0", "SOP-001   |   版本 1.0"))
    d.text(p("STANDARD OPERATING PROCEDURE", "标准作业流程"), size=10, color=accent, bold=True, after=2)
    d.text(p("Receiving Goods at the Warehouse", "仓库收货作业流程"), "Title", size=24, after=10)
    t = d.table(2, (None, 4.4, 4.4, 4.4))
    for i, (name, value) in enumerate(p((("Number", "SOP-001"), ("Version", "1.0"), ("Valid from", "1 February 2027"), ("Owner", "Warehouse manager")), (("编号", "SOP-001"), ("版本", "1.0"), ("生效日期", "2027 年 2 月 1 日"), ("负责人", "仓库主管")))):
        for r, text in enumerate((name, value)):
            d.shade(t.cell(r, i), soft)
            d.pad(t.cell(r, i), .2 if r == 0 else 0, .3, 0 if r == 0 else .2, .2)
            d.fill(t.cell(r, i).paragraphs[0], text, 8.5 if r == 0 else 10.5, MUTED if r == 0 else None, r == 1, after=0)
    d.doc.add_heading(p("1. Purpose", "1. 目的"), 1)
    d.text(p("Every delivery is checked the same way, so that stock figures are right and damage is found before we sign.", "统一收货检查方法，确保库存数据准确，并在签收前发现破损。"))
    d.doc.add_heading(p("2. Who does what", "2. 职责分工"), 1)
    d.grid(*p((("Role", "Responsible for"), [("Receiving clerk", "Counts and checks goods, fills in the receiving form"), ("Forklift driver", "Unloads and moves pallets, keeps the bay clear"), ("Warehouse manager", "Decides on damaged or missing goods")]),
              (("岗位", "职责"), [("收货员", "清点、检查货物，填写收货单"), ("叉车司机", "卸货与转运，保持卸货区畅通"), ("仓库主管", "处理破损与短缺")])), (4.6, None), accent)
    d.doc.add_heading(p("3. Steps", "3. 操作步骤"), 1)
    steps = p([("Check the papers", "Compare the delivery note with the order. No order number: call the manager.", "2 min"), ("Look before unloading", "Take a photo if boxes are wet, open or crushed.", "3 min"), ("Unload", "Place pallets in the marked area only. Nobody stands behind the truck.", "15 min"), ("Count", "Count every box. Open one box in ten and count the items.", "20 min"), ("Sign", "Write missing or damaged goods on the note before signing.", "2 min"), ("Record", "Enter the quantities in the stock system on the same day.", "5 min")],
              [("核对单据", "送货单与订单逐项比对；没有订单号时联系主管。", "2 分钟"), ("卸货前查看", "外箱潮湿、开口或压坏时先拍照。", "3 分钟"), ("卸货", "托盘只放在划线区域，车后禁止站人。", "15 分钟"), ("清点", "逐箱清点，每十箱开一箱核对内装数量。", "20 分钟"), ("签收", "先在送货单上注明短缺或破损，再签字。", "2 分钟"), ("录入", "当天将实收数量录入库存系统。", "5 分钟")])
    t = d.table(len(steps), (1.3, None, 2.4))
    for i, (row, (head, body, time)) in enumerate(zip(t.rows, steps), 1):
        a, b, c = row.cells
        d.shade(a, accent)
        for cell in row.cells:
            d.edge(cell, WHITE if cell is a else LINE, 12 if cell is a else 4)
            d.pad(cell, .2, .3, .2, .2)
        d.fill(a.paragraphs[0], str(i), 15, WHITE, True, A.CENTER, after=0)
        d.fill(b.paragraphs[0], head, 10.5, None, True, after=1)
        d.text(body, where=b, after=0)
        d.fill(c.paragraphs[0], time, 9.5, MUTED, align=A.RIGHT, after=0)
        row._tr.get_or_add_trPr().insert(0, node("cantSplit"))
    d.doc.add_heading(p("4. Safety", "4. 安全要求"), 1)
    warn = d.table(1, (None,)).cell(0, 0)
    d.shade(warn, "FDF3E4")
    d.edge(warn, "D98A1F", 24, ("left",))
    d.pad(warn, .3, .45, .3, .4)
    d.fill(warn.paragraphs[0], p("Wear safety shoes and a high-visibility vest. Stop work if the floor is wet or a pallet is unstable.", "必须穿安全鞋和反光背心。地面湿滑或托盘不稳时立即停止作业。"), 10.5, None, True, after=0)
    d.doc.add_heading(p("5. Checklist before closing", "5. 完成前检查"), 1)
    for line in p(["Delivery note signed and filed", "Photos of damage sent to the manager", "Quantities entered in the system", "Receiving area clean and empty"], ["送货单已签字并归档", "破损照片已发给主管", "数量已录入系统", "收货区已清空并打扫"]):
        d.text("☐   " + line, after=4).paragraph_format.keep_with_next = True
    d.doc.add_heading(p("6. Changes", "6. 修订记录"), 1)
    d.grid(*p((("Version", "Date", "Change", "Approved by"), [("1.0", "1 February 2027", "First release", "Name"), ("", "", "", "")]), (("版本", "日期", "修订内容", "批准人"), [("1.0", "2027-02-01", "首次发布", "姓名"), ("", "", "", "")])), (2.4, 4, None, 3.6), accent)
    d.save()


def newsletter(lang):
    p = lambda en, zh: pick(lang, en, zh)
    accent, deep, soft = "D1495B", "1D3557", "F6F1EB"
    d = Doc(lang, "newsletter", p("Newsletter", "企业内刊"), accent, side=1.6, top=1.4, bottom=1.3)
    d.style("Normal", 10, INK, after=5, line=1.3)
    line = d.right_tab(d.text(p("Issue 12", "第 12 期"), size=9, color=MUTED, bold=True, after=2))
    d.fill(line, "\t" + p("January 2027", "2027 年 1 月"), 9, MUTED, True)
    d.rule(d.text(p("The Monthly Note", "月度简报"), "Title", size=38, color=deep, align=A.CENTER, after=2), deep, size=18, space=8)
    d.text(p("News and stories from the whole team", "来自每个团队的新闻与故事"), size=10.5, color=MUTED, align=A.CENTER, before=5, after=8)
    hero = d.table(1, (None, 6.2))
    a, b = hero.rows[0].cells
    d.shade(a, deep)
    d.shade(b, accent)
    d.pad(a, .8, .8, .7, .7)
    d.pad(b, .8, .7, .7, .6)
    d.fill(a.paragraphs[0], p("COVER STORY", "封面故事"), 9, "F2C6A0", True, after=6)
    d.text(p("Our new workshop opens its doors", "新工坊正式启用"), size=23, color=WHITE, bold=True, after=7, where=a).paragraph_format.line_spacing = 1.1
    d.text(p("After nine months of building, 60 colleagues moved in last week. The roof now makes a third of the power we use, and everyone has a window.", "经过九个月的建设，60 位同事上周搬入新工坊。屋顶太阳能提供三分之一的用电，每个工位都靠窗。"), color="E3E8F0", where=a)
    d.fill(b.paragraphs[0], p("IN NUMBERS", "数字看本月"), 9, WHITE, True, after=6)
    for big, small in p([("60", "people in the new workshop"), ("1,250", "orders shipped in December"), ("4.8 / 5", "customer rating")], [("60 人", "搬入新工坊"), ("1,250 单", "十二月发货量"), ("4.8 / 5", "客户评分")]):
        d.text(big, size=20, color=WHITE, bold=True, after=0, where=b)
        d.text(small, size=9, color="FBE3E5", after=7, where=b)
    d.text("", size=4, after=4)
    body = d.table(1, (None, 6.2))
    a, b = body.rows[0].cells
    d.pad(a, .1, 0, 0, .7)
    d.shade(b, soft)
    d.pad(b, .6, .6, .5, .5)
    first = True
    for head, text in p(
        [("Meet Priya, our first apprentice", "Priya joined in September and already runs the small press alone. \"I ask a lot of questions,\" she says, \"and nobody has ever sighed.\" Two more apprentices start in spring."),
         ("A quieter way to work on Fridays", "Since November, Friday mornings are free of meetings. In the survey, 81% said they finish more. We keep the rule for the whole year."),
         ("Thank you, night shift", "When the storm cut the power on 9 December, the night team moved 300 parcels by hand. Every one of them arrived on time.")],
        [("认识一下小雅：我们的第一位学徒", "小雅去年九月加入，现在已能独立操作小型印刷机。她说：“我问题特别多，但从来没有人嫌烦。”今年春天还将有两位学徒加入。"),
         ("周五上午，不开会", "从去年十一月起，周五上午不安排会议。调查中 81% 的同事表示效率更高，这一做法将延续全年。"),
         ("感谢夜班同事", "12 月 9 日暴风雨导致停电，夜班团队手工搬运 300 件包裹，全部准时送达。")]):
        q = a.paragraphs[0] if first else a.add_paragraph()
        d.fill(q, head, 14, deep, True, before=0 if first else 9, after=3)
        d.text(text, where=a)
        first = False
    d.fill(b.paragraphs[0], p("Dates", "近期日程"), 14, accent, True, after=5)
    for when, what in p([("28 Jan", "First aid course"), ("3 Feb", "Open day for families"), ("11 Feb", "Town hall meeting"), ("26 Feb", "Ski trip")], [("1 月 28 日", "急救培训"), ("2 月 3 日", "家属开放日"), ("2 月 11 日", "全员大会"), ("2 月 26 日", "滑雪活动")]):
        q = d.text(when + "   ", size=9.5, color=deep, bold=True, where=b, after=4)
        d.fill(q, what, 9.5)
    d.text(p("Welcome", "欢迎新同事"), size=14, color=accent, bold=True, before=10, after=5, where=b)
    for who in p(["Omar, customer service", "Lena, workshop", "Tom, accounts"], ["张磊，客户服务", "何静，工坊", "赵宁，财务"]):
        d.text(who, size=9.5, where=b, after=3)
    d.text(p("Your story here", "欢迎投稿"), size=14, color=accent, bold=True, before=10, after=5, where=b)
    d.text(p("Send ideas to news@example.com by the 20th.", "请在每月 20 日前发送至 news@example.com。"), size=9.5, where=b)
    d.save()


def build(lang):
    for make in (cover_letter, modern_resume, proposal, weekly_report, procedure, newsletter):
        make(lang)
