"""Business plan deck. Colours and fonts come from the theme, so changing the theme recolours it."""
from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.enum.dml import MSO_THEME_COLOR as T
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

from common import CJK, LATIN, OUT, pick

THEME = {"dk1": "1F2937", "lt1": "FFFFFF", "dk2": "14213D", "lt2": "F4F1EA", "accent1": "E4572E", "accent2": "14213D",
         "accent3": "2A9D8F", "accent4": "E9A23B", "accent5": "6C7A89", "accent6": "B8C4CE", "hlink": "2F6FED", "folHlink": "6C7A89"}
INK, WHITE, NAVY, CREAM, ACCENT, TEAL, AMBER, GREY = T.TEXT_1, T.BACKGROUND_1, T.TEXT_2, T.BACKGROUND_2, T.ACCENT_1, T.ACCENT_3, T.ACCENT_4, T.ACCENT_5

TEXT = {
    "en": dict(
        name="Business Plan", sub="A clear plan for the next three years", who="Your Company   |   January 2027",
        agenda=("What we will cover", ["The opportunity", "Our solution", "Market and customers", "Business model", "Plan and milestones", "Team and funding"]),
        problem=("Small teams lose a day a week to busywork", [("6.5 h", "spent each week copying data between tools"), ("3 in 5", "teams still track orders in email"), ("$9k", "lost per person each year")], "Source: replace with your own research"),
        solution=("One place for orders, stock and invoices", [("Connect", "Bring in orders from every sales channel in minutes."), ("Automate", "Stock, invoices and reminders update by themselves."), ("Understand", "See margin and cash flow at a glance, every day.")]),
        market=("A growing market with room for a focused product", ["2025", "2026", "2027", "2028", "2029"], (4.2, 5.1, 6.3, 7.6, 9.1), "Market size, $ billion",
                [("$9.1B", "total market by 2029"), ("$1.4B", "our target segment"), ("21%", "growth a year")]),
        customers=("Who we serve first", [("Online shops", "5 to 50 staff", "Sell on three or more channels and need one stock count."), ("Local makers", "2 to 15 staff", "Take custom orders and lose track of deadlines."), ("Wholesalers", "20 to 100 staff", "Send hundreds of invoices and chase payments by hand.")]),
        model=("How we make money", ("Plan", "Starter", "Team", "Business"), [("Price per month", "$19", "$49", "$129"), ("Users", "2", "10", "Unlimited"), ("Orders per month", "500", "5,000", "Unlimited"), ("Support", "Email", "Chat", "Priority")]),
        compare=("Why customers choose us", ("", "Us", "Spreadsheets", "Large suites"), [("Ready in a day", "Yes", "Yes", "No"), ("Updates by itself", "Yes", "No", "Yes"), ("Fair price for small teams", "Yes", "Yes", "No"), ("Help from real people", "Yes", "No", "Partly")]),
        road=("Milestones for the next 18 months", [("Q1 2027", "Launch", "Public release and first 100 customers"), ("Q3 2027", "Grow", "Partner program and two new channels"), ("Q1 2028", "Expand", "Open in three more countries"), ("Q3 2028", "Profit", "Cover all costs from revenue")]),
        money=("We expect to break even in the third year", ["2027", "2028", "2029"], ("Revenue", (0.6, 1.9, 4.2)), ("Costs", (1.3, 2.2, 3.4)), "$ million"),
        team=("The people behind the plan", [("Full Name", "Chief executive", "Built and sold a retail software company."), ("Full Name", "Technology", "Led platform teams for ten years."), ("Full Name", "Sales", "Opened six markets from scratch."), ("Full Name", "Design", "Shipped products used by millions.")]),
        ask=("We are raising $1.5 million", "To reach 2,000 customers and break even in 2029", [("Product", 45), ("Sales and marketing", 35), ("Operations", 20)]),
        end=("Thank you", "you@example.com   |   example.com"),
    ),
    "zh": dict(
        name="商业计划书", sub="未来三年的清晰规划", who="您的公司名称   |   2027 年 1 月",
        agenda=("目录", ["市场机会", "解决方案", "市场与客户", "商业模式", "规划与里程碑", "团队与融资"]),
        problem=("小团队每周有一天耗在重复劳动上", [("6.5 小时", "每周在不同工具之间复制数据"), ("3/5", "的团队仍用邮件和聊天跟踪订单"), ("6 万元", "平均每人每年的隐性损失")], "数据来源：请替换为您自己的调研"),
        solution=("订单、库存、账单，一处管理", [("连接", "几分钟接入所有销售渠道的订单。"), ("自动", "库存、账单和提醒自动更新，无需人工核对。"), ("看清", "每天一眼看清利润和现金流。")]),
        market=("市场持续增长，专注型产品仍有空间", ["2025", "2026", "2027", "2028", "2029"], (30, 36, 45, 54, 65), "市场规模（亿元）",
                [("65 亿", "2029 年市场总规模"), ("10 亿", "我们的目标市场"), ("21%", "年均增长率")]),
        customers=("我们首先服务谁", [("网店商家", "5 至 50 人", "在三个以上平台销售，需要统一库存。"), ("本地工坊", "2 至 15 人", "接定制订单，经常错过交付日期。"), ("批发商", "20 至 100 人", "每月上百张账单，靠人工催款。")]),
        model=("我们如何盈利", ("方案", "基础版", "团队版", "企业版"), [("每月价格", "¥99", "¥299", "¥899"), ("用户数", "2", "10", "不限"), ("每月订单", "500", "5,000", "不限"), ("支持方式", "邮件", "在线客服", "专属顾问")]),
        compare=("客户为什么选择我们", ("", "我们", "电子表格", "大型系统"), [("一天内上手", "是", "是", "否"), ("数据自动更新", "是", "否", "是"), ("小团队用得起", "是", "是", "否"), ("真人服务支持", "是", "否", "部分")]),
        road=("未来 18 个月的里程碑", [("2027 Q1", "上线", "正式发布，获得首批 100 家客户"), ("2027 Q3", "增长", "启动合作伙伴计划，新增两个渠道"), ("2028 Q1", "扩张", "进入三个新的区域市场"), ("2028 Q3", "盈利", "收入覆盖全部成本")]),
        money=("预计第三年实现盈亏平衡", ["2027", "2028", "2029"], ("收入", (400, 1300, 2900)), ("成本", (900, 1500, 2300)), "单位：万元"),
        team=("计划背后的团队", [("姓名", "首席执行官", "曾创办并出售一家零售软件公司。"), ("姓名", "技术负责人", "十年平台研发管理经验。"), ("姓名", "销售负责人", "从零开拓过六个区域市场。"), ("姓名", "设计负责人", "负责过百万用户级产品。")]),
        ask=("本轮计划融资 1,000 万元", "目标：服务 2,000 家客户，2029 年实现盈亏平衡", [("产品研发", 45), ("市场与销售", 35), ("运营", 20)]),
        end=("谢谢", "you@example.com   |   example.com"),
    ),
}


def set_theme(prs, lang, theme):
    part = next(r.target_part for r in prs.slide_master.part.rels.values() if r.reltype.endswith("/theme"))
    root = etree.fromstring(part.blob)
    scheme = root.find(".//" + qn("a:clrScheme"))
    scheme.set("name", "Ziziyi Business")
    for key, value in theme.items():
        node = scheme.find(qn("a:" + key))
        for child in list(node):
            node.remove(child)
        etree.SubElement(node, qn("a:srgbClr")).set("val", value)
    for kind in ("a:majorFont", "a:minorFont"):
        fonts = root.find(".//" + qn(kind))
        fonts.find(qn("a:latin")).set("typeface", LATIN)
        fonts.find(qn("a:ea")).set("typeface", CJK)
    part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def new_presentation(lang, theme):
    """An empty 16:9 deck and its one layout, a slide with a title."""
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    set_theme(prs, lang, theme)
    title_only = prs.slide_layouts[5]
    # The default layouts are 4:3: put the title where these slides have it, and keep only this layout
    for holder in list(title_only.placeholders):
        if holder.placeholder_format.type != 1:
            holder._element.getparent().remove(holder._element)
    for owner in (prs.slide_master, title_only):
        for holder in list(owner.placeholders):
            if holder.placeholder_format.type == 1:
                holder.left, holder.top, holder.width, holder.height = Inches(.8), Inches(.6), Inches(11.7), Inches(.9)
            elif owner is prs.slide_master:
                holder.left = Emu(int(holder.left * 4 / 3))
                holder.width = Emu(int(holder.width * 4 / 3))
    layouts = prs.slide_layouts
    for layout in list(layouts):
        if layout.name != title_only.name:
            layouts.remove(layout)
    return prs, title_only


def build(lang):
    t = TEXT[lang]
    prs, title_only = new_presentation(lang, THEME)

    def slide(title, dark=False, bg=None, size=30, box=None):
        s = prs.slides.add_slide(title_only)
        s.background.fill.solid()
        s.background.fill.fore_color.theme_color = bg or (NAVY if dark else WHITE)
        h = s.shapes.title
        if box:
            h.left, h.top, h.width, h.height = (Inches(v) for v in box)
        frame = h.text_frame
        frame.word_wrap, frame.vertical_anchor = True, MSO_ANCHOR.MIDDLE
        frame.margin_left = frame.margin_right = 0
        frame.text = title
        para = frame.paragraphs[0]
        para.alignment = PP_ALIGN.LEFT
        para.font.size, para.font.bold, para.font.color.theme_color = Pt(size), True, WHITE if dark else NAVY
        return s

    def rect(s, x, y, w, h, color, shape=MSO_SHAPE.RECTANGLE):
        r = s.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
        r.fill.solid()
        r.fill.fore_color.theme_color = color
        r.line.fill.background()
        # The theme's style would add an edge
        r._element.remove(r._element.find(qn("p:style")))
        if shape == MSO_SHAPE.ROUNDED_RECTANGLE:
            r.adjustments[0] = min(.5, .08 / min(w, h))
        return r

    def text(s, x, y, w, h, value, size=16, color=INK, bold=False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
        frame = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)).text_frame
        frame.word_wrap, frame.vertical_anchor = True, anchor
        frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
        para = frame.paragraphs[0]
        run = para.add_run()
        run.text, para.alignment, para.line_spacing = value, align, 1.1
        run.font.size, run.font.bold, run.font.color.theme_color = Pt(size), bold, color
        return frame

    def number(s, dark=False):
        text(s, 12.0, 6.95, .55, .3, str(len(prs.slides)), 10, GREY, align=PP_ALIGN.RIGHT)

    # 1 cover
    s = slide(t["name"], True, size=54, box=(.9, 2.35, 7.6, 1.5))
    rect(s, 9.4, 0, 3.94, 7.5, ACCENT)
    rect(s, 9.4, 3.75, 1.97, 3.75, AMBER)
    rect(s, 11.37, 0, 1.97, 3.75, CREAM)
    rect(s, 11.37, 3.75, 1.97, 1.9, TEAL)
    rect(s, .9, 2.05, .9, .08, ACCENT)
    text(s, .9, 3.95, 7.6, .6, t["sub"], 20, T.ACCENT_6)
    text(s, .9, 6.5, 7.6, .4, t["who"], 13, T.ACCENT_6)

    # 2 agenda
    s = slide(t["agenda"][0], bg=CREAM)
    for i, item in enumerate(t["agenda"][1]):
        x, y = .8 + (i % 2) * 6.0, 2.1 + (i // 2) * 1.5
        text(s, x, y, 1.0, .8, f"{i + 1:02}", 32, ACCENT, True, anchor=MSO_ANCHOR.MIDDLE)
        text(s, x + 1.1, y, 4.4, .8, item, 20, NAVY, anchor=MSO_ANCHOR.MIDDLE)
        rect(s, x, y + 1.0, 5.5, .015, T.ACCENT_6)
    number(s)

    # 3 problem
    s = slide(t["problem"][0])
    for i, (big, label) in enumerate(t["problem"][1]):
        x = .8 + i * 4.0
        rect(s, x, 2.2, 3.7, 3.4, NAVY if i == 0 else CREAM)
        text(s, x + .4, 2.7, 3.0, 1.0, big, 40, WHITE if i == 0 else ACCENT, True)
        text(s, x + .4, 4.0, 2.95, 1.3, label, 17, WHITE if i == 0 else INK)
    text(s, .8, 6.2, 9, .4, t["problem"][2], 11, GREY)
    number(s)

    # 4 solution
    s = slide(t["solution"][0])
    for i, ((head, body), color) in enumerate(zip(t["solution"][1], (ACCENT, TEAL, AMBER))):
        x = .8 + i * 4.0
        rect(s, x, 2.2, 3.7, 3.6, CREAM)
        rect(s, x, 2.2, 3.7, .1, color)
        circle = rect(s, x + .4, 2.75, .7, .7, color, MSO_SHAPE.OVAL)
        circle.text_frame.text = str(i + 1)
        para = circle.text_frame.paragraphs[0]
        para.alignment, para.font.size, para.font.bold, para.font.color.theme_color = PP_ALIGN.CENTER, Pt(18), True, WHITE
        text(s, x + .4, 3.75, 2.9, .5, head, 22, NAVY, True)
        text(s, x + .4, 4.4, 2.95, 1.2, body, 15)
    number(s)

    def style_axes(chart, legend=False, fmt="General"):
        chart.font.size = Pt(12)
        chart.has_legend = legend
        if legend:
            chart.legend.position, chart.legend.include_in_layout = XL_LEGEND_POSITION.TOP, False
        chart.value_axis.visible = False
        chart.value_axis.has_major_gridlines = False
        chart.category_axis.format.line.color.theme_color = T.ACCENT_6
        plot = chart.plots[0]
        plot.gap_width, plot.has_data_labels = 55, True
        plot.data_labels.number_format, plot.data_labels.number_format_is_linked = fmt, False
        plot.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
        plot.data_labels.font.size, plot.data_labels.font.bold = Pt(13), True

    # 5 market
    title, years, sizes, unit, facts = t["market"]
    s = slide(title)
    text(s, .8, 1.75, 7, .35, unit, 13, GREY)
    data = CategoryChartData()
    data.categories = years
    data.add_series(unit, sizes)
    chart = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(.6), Inches(2.1), Inches(7.6), Inches(4.5), data).chart
    chart.has_title = False
    style_axes(chart, fmt="0.0" if lang == "en" else "0")
    series = chart.plots[0].series[0]
    for i in range(len(years)):
        point = series.points[i].format.fill
        point.solid()
        point.fore_color.theme_color = ACCENT if i == len(years) - 1 else T.ACCENT_6
    for i, (big, label) in enumerate(facts):
        y = 2.1 + i * 1.5
        rect(s, 8.9, y, .06, 1.1, ACCENT)
        text(s, 9.2, y, 3.4, .65, big, 30, NAVY, True)
        text(s, 9.2, y + .68, 3.4, .5, label, 14, GREY)
    number(s)

    # 6 customers
    s = slide(t["customers"][0], bg=CREAM)
    for i, (head, size, body) in enumerate(t["customers"][1]):
        x = .8 + i * 4.0
        rect(s, x, 2.1, 3.7, 3.9, WHITE)
        text(s, x + .4, 2.55, 2.95, .5, head, 22, NAVY, True)
        text(s, x + .4, 3.15, 2.95, .4, size, 14, ACCENT, True)
        rect(s, x + .4, 3.75, 2.9, .015, T.ACCENT_6)
        text(s, x + .4, 4.0, 2.95, 1.7, body, 15)
    number(s)

    def table(s, heads, rows, highlight):
        n = len(heads)
        shape = s.shapes.add_table(len(rows) + 1, n, Inches(.8), Inches(2.0), Inches(11.7), Inches(.78 * (len(rows) + 1)))
        grid = shape.table
        grid.columns[0].width = Inches(4.2)
        for c in range(1, n):
            grid.columns[c].width = Inches(7.5 / (n - 1))
        for r, values in enumerate([heads, *rows]):
            for c, value in enumerate(values):
                cell = grid.cell(r, c)
                cell.text, cell.vertical_anchor = value, MSO_ANCHOR.MIDDLE
                cell.margin_left = Inches(.25)
                cell.fill.solid()
                cell.fill.fore_color.theme_color = (ACCENT if c == highlight else NAVY) if r == 0 else CREAM if c == highlight else WHITE
                para = cell.text_frame.paragraphs[0]
                para.alignment = PP_ALIGN.LEFT if c == 0 else PP_ALIGN.CENTER
                para.font.size, para.font.bold = Pt(16), r == 0 or c == highlight
                para.font.color.theme_color = WHITE if r == 0 else NAVY if c == highlight or c == 0 else INK

    # 7 model, 8 comparison
    for key, highlight in (("model", 2), ("compare", 1)):
        s = slide(t[key][0])
        table(s, t[key][1], t[key][2], highlight)
        number(s)

    # 9 roadmap
    s = slide(t["road"][0])
    rect(s, .8, 3.33, 11.7, .04, T.ACCENT_6)
    for i, ((when, head, body), color) in enumerate(zip(t["road"][1], (ACCENT, AMBER, TEAL, NAVY))):
        x = .8 + i * 3.0
        text(s, x, 2.5, 2.7, .4, when, 15, GREY, True)
        rect(s, x, 3.2, .3, .3, color, MSO_SHAPE.OVAL)
        text(s, x, 3.85, 2.7, .5, head, 22, NAVY, True)
        text(s, x, 4.45, 2.55, 1.4, body, 15)
    number(s)

    # 10 finance
    title, years, a, b, unit = t["money"]
    s = slide(title)
    text(s, .8, 1.6, 7, .35, unit, 13, GREY)
    data = CategoryChartData()
    data.categories = years
    for name, values in (a, b):
        data.add_series(name, values)
    chart = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(.6), Inches(1.9), Inches(12), Inches(4.8), data).chart
    style_axes(chart, True, "#,##0.0" if lang == "en" else "#,##0")
    chart.plots[0].overlap = -5
    for series, color in zip(chart.plots[0].series, (ACCENT, T.ACCENT_6)):
        series.format.fill.solid()
        series.format.fill.fore_color.theme_color = color
    number(s)

    # 11 team
    s = slide(t["team"][0], bg=CREAM)
    for i, ((name, role, body), color) in enumerate(zip(t["team"][1], (ACCENT, TEAL, AMBER, NAVY))):
        x = .8 + i * 3.0
        rect(s, x, 2.0, 2.7, 4.2, WHITE)
        rect(s, x + .35, 2.4, 1.1, 1.1, color, MSO_SHAPE.OVAL)
        text(s, x + .35, 3.75, 2.1, .4, name, 18, NAVY, True)
        text(s, x + .35, 4.2, 2.1, .4, role, 13, ACCENT, True)
        text(s, x + .35, 4.7, 2.05, 1.3, body, 13)
    number(s)

    # 12 ask
    title, sub, parts = t["ask"]
    s = slide(title, True, size=38, box=(.8, 1.0, 11.7, 1.0))
    text(s, .8, 2.05, 11, .5, sub, 18, T.ACCENT_6)
    x = .8
    for (label, share), color in zip(parts, (ACCENT, AMBER, TEAL)):
        w = 11.7 * share / 100
        rect(s, x, 3.6, w - .06, 1.0, color)
        text(s, x + .25, 3.6, w - .4, 1.0, f"{share}%", 26, WHITE, True, anchor=MSO_ANCHOR.MIDDLE)
        text(s, x, 4.8, w - .2, .8, label, 16, WHITE)
        x += w

    # 13 end
    s = slide(t["end"][0], True, bg=ACCENT, size=54, box=(.9, 2.6, 11, 1.4))
    text(s, .9, 4.1, 11, .5, t["end"][1], 18, WHITE)

    prs.core_properties.title, prs.core_properties.author = t["name"], "Ziziyi Office"
    prs.save(OUT / f"business-plan-{lang}.pptx")
