from datetime import date

from openpyxl import Workbook
from openpyxl.chart import BarChart, DoughnutChart, Reference
from openpyxl.chart.series import DataPoint, SeriesLabel
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.text import RichText, Text
from openpyxl.chart.title import Title
from openpyxl.drawing.text import CharacterProperties, Font as TextFont, Paragraph, ParagraphProperties, RegularTextRun
from openpyxl.drawing.line import LineProperties
from openpyxl.formatting.rule import DataBarRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as col
from openpyxl.worksheet.datavalidation import DataValidation

from common import AMBER, BLUE, CORAL, INK, LINE, MUTED, NAVY, OUT, SOFT, TEAL, WHITE, font_name, pick


class Sheet:
    """A worksheet with the few styles the templates share."""

    def __init__(self, book, title, lang, widths):
        self.ws = book.create_sheet(title)
        self.name = font_name(lang)
        self.ws.sheet_view.showGridLines = False
        for i, width in enumerate(widths, 1):
            self.ws.column_dimensions[col(i)].width = width

    def put(self, ref, value=None, size=10, bold=False, color=INK, fill=None, fmt=None, h=None, v="center", wrap=False, line=None, indent=0):
        cell = self.ws[ref]
        if value is not None:
            cell.value = value
        cell.font = Font(name=self.name, size=size, bold=bold, color=color)
        cell.alignment = Alignment(horizontal=h, vertical=v, wrap_text=wrap, indent=indent)
        if fill:
            cell.fill = PatternFill("solid", fgColor=fill)
        if fmt:
            cell.number_format = fmt
        if line:
            cell.border = Border(bottom=Side("thin", color=line))
        return cell

    def band(self, cells, **style):
        for row in self.ws[cells]:
            for cell in row:
                self.put(cell.coordinate, **style)

    def print_setup(self, area, landscape=False, lang="en"):
        ws = self.ws
        ws.print_area = area
        ws.page_setup.orientation = "landscape" if landscape else "portrait"
        ws.page_setup.paperSize = 9 if lang == "zh" else 1
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.print_options.horizontalCentered = True
        ws.page_margins.left = ws.page_margins.right = 0.5


def new_book(lang, title):
    book = Workbook()
    book.remove(book.active)
    book.properties.creator, book.properties.title = "Ziziyi Office", title
    # Values are worked out by the program that opens the file
    book.calculation.fullCalcOnLoad = True
    return book


def money(lang):
    return pick(lang, '"$"#,##0.00', '"¥"#,##0.00')


def whole_money(lang):
    return pick(lang, '"$"#,##0', '"¥"#,##0')


def tidy(chart, w, h):
    chart.width, chart.height = w, h
    for axis in ("x_axis", "y_axis"):
        if hasattr(chart, axis):
            getattr(chart, axis).delete = False
    chart.graphical_properties = GraphicalProperties(ln=LineProperties(solidFill=LINE))
    return chart


def chart_font(lang, size, bold=False, color=MUTED):
    face = TextFont(typeface=font_name(lang))
    return CharacterProperties(sz=size * 100, b=bold, solidFill=color, latin=face, ea=face)


def chart_title(lang, value):
    style = chart_font(lang, 12, True, INK)
    paragraph = Paragraph(pPr=ParagraphProperties(defRPr=style), r=[RegularTextRun(rPr=style, t=value)])
    return Title(tx=Text(rich=RichText(p=[paragraph])), overlay=False)


def chart_text(lang, size=9):
    style = chart_font(lang, size)
    return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=style), endParaRPr=style)])


def paint(series, color):
    series.graphicalProperties.solidFill = color
    series.graphicalProperties.line.noFill = True


def plain_axes(chart, lang, fmt="#,##0"):
    # openpyxl puts both axes on the left
    chart.x_axis.axPos, chart.y_axis.numFmt = "b", fmt
    chart.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill=LINE))
    chart.x_axis.txPr = chart.y_axis.txPr = chart_text(lang)


def invoice(lang):
    book = new_book(lang, pick(lang, "Invoice", "费用结算单"))
    s = Sheet(book, pick(lang, "Invoice", "结算单"), lang, [2, 40, 11, 15, 11, 17, 2])
    p, put, cur = (lambda en, zh: pick(lang, en, zh)), s.put, money(lang)
    ws = s.ws
    s.band("A1:G5", fill=NAVY)
    put("B2", p("Your Company", "您的公司名称"), 18, True, WHITE, NAVY)
    put("B3", p("123 Market Street, Seattle, WA 98101", "上海市示例路 123 号"), 9, color="C9D5E3", fill=NAVY)
    put("B4", p("billing@example.com  |  +1 555 010 0100", "billing@example.com  |  021-0000 0000"), 9, color="C9D5E3", fill=NAVY)
    ws.merge_cells("D2:F3")
    put("D2", p("INVOICE", "费用结算单"), 24, True, WHITE, NAVY, h="right")
    ws.row_dimensions[1].height = 10
    ws.row_dimensions[2].height = 28
    ws.row_dimensions[5].height = 10

    put("B7", p("BILL TO", "客户信息"), 9, True, TEAL)
    for row, text in zip((8, 9, 10), p(("Client name", "Client address", "client@example.com"), ("客户名称", "客户地址", "client@example.com"))):
        put(f"B{row}", text, 11 if row == 8 else 10, row == 8, INK if row == 8 else MUTED)
    fields = ((7, p("Invoice no.", "单号"), "INV-0001", None), (8, p("Date", "日期"), date(2027, 1, 15), "yyyy-mm-dd"),
              (9, p("Terms (days)", "账期（天）"), 30, "0"), (10, p("Due date", "到期日"), "=F8+F9", "yyyy-mm-dd"))
    for row, label, value, fmt in fields:
        ws.merge_cells(f"D{row}:E{row}")
        put(f"D{row}", label, color=MUTED, h="right")
        put(f"F{row}", value, bold=True, fmt=fmt, h="right")

    for c, label, h in zip("BCDEF", p(("Description", "Qty", "Unit price", "Tax", "Amount"), ("项目说明", "数量", "单价", "税率", "金额")), ("left", "right", "right", "right", "right")):
        put(f"{c}12", label, 10, True, WHITE, TEAL, h=h, indent=1 if c == "B" else 0)
    ws.row_dimensions[12].height = 24
    items = p([("Website design", 1, 2400, .1), ("Content writing (pages)", 8, 95, .1), ("Hosting, 12 months", 12, 25, 0)],
              [("网站设计", 1, 12000, .06), ("内容撰写（页）", 8, 450, .06), ("服务器托管（月）", 12, 180, 0)])
    first, last = 13, 24
    for row in range(first, last + 1):
        item = items[row - first] if row - first < len(items) else (None,) * 4
        for c, value, fmt in zip("BCDE", item, (None, "General", cur, "0%")):
            put(f"{c}{row}", value, fmt=fmt, line=LINE, h="left" if c == "B" else "right", indent=1 if c == "B" else 0)
        put(f"F{row}", f'=IF(OR(C{row}="",D{row}=""),"",C{row}*D{row})', fmt=cur, line=LINE, h="right")
        ws.row_dimensions[row].height = 21
    totals = ((26, p("Subtotal", "小计"), f"=SUM(F{first}:F{last})"), (27, p("Discount", "折扣"), 0),
              (28, p("Tax", "税额"), f"=IF(F26=0,0,SUMPRODUCT(C{first}:C{last},D{first}:D{last},E{first}:E{last})*(1-F27/F26))"))
    for row, label, value in totals:
        put(f"E{row}", label, color=MUTED, h="right")
        put(f"F{row}", value, fmt=cur, h="right")
    ws.merge_cells("D30:E30")
    s.band("D30:F30", fill=NAVY)
    put("D30", p("TOTAL DUE", "应付总额"), 11, True, WHITE, NAVY, h="right")
    put("F30", "=F26-F27+F28", 13, True, WHITE, NAVY, cur, "right")
    ws.row_dimensions[30].height = 30
    put("B26", p("PAYMENT DETAILS", "收款信息"), 9, True, TEAL)
    for row, text in zip((27, 28, 29), p(("Bank: Example Bank", "Account: 0000 0000 0000", "Reference: invoice number"), ("开户行：示例银行", "账号：0000 0000 0000 0000", "备注：请注明单号"))):
        put(f"B{row}", text, color=MUTED)
    put("B32", p("Thank you for your business.", "感谢您的合作。"), color=MUTED)
    s.print_setup("A1:G33", lang=lang)
    book.save(OUT / f"invoice-{lang}.xlsx")


def budget(lang):
    p, cur = (lambda en, zh: pick(lang, en, zh)), whole_money(lang)
    book = new_book(lang, p("Annual budget", "年度预算表"))
    overview_name, plan_name = p("Overview", "总览"), p("Budget", "预算明细")
    o = Sheet(book, overview_name, lang, [2] + [13.5] * 10 + [2])
    s = Sheet(book, plan_name, lang, [2, 24] + [10.5] * 12 + [13, 2])
    k = p(1, 7)
    months = p("Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split(), [f"{i} 月" for i in range(1, 13)])
    income = [(p("Salary", "工资"), [5200] * 12), (p("Freelance", "兼职"), [400, 400, 600, 300, 500, 700, 200, 400, 600, 500, 800, 900]), (p("Other", "其他收入"), [0, 0, 0, 350, 0, 0, 0, 0, 0, 0, 0, 1000])]
    costs = [(p("Housing", "住房"), [1650] * 12), (p("Food", "餐饮"), [620, 600, 640, 610, 650, 680, 720, 690, 640, 630, 660, 820]),
             (p("Transport", "交通"), [240, 240, 260, 230, 240, 300, 380, 320, 240, 240, 250, 300]), (p("Utilities", "水电通讯"), [210, 205, 190, 170, 160, 175, 200, 205, 170, 175, 195, 215]),
             (p("Health", "医疗健康"), [120, 120, 180, 120, 120, 120, 120, 200, 120, 120, 120, 120]), (p("Fun and travel", "娱乐旅行"), [180, 220, 200, 260, 240, 420, 1400, 600, 220, 240, 260, 700]),
             (p("Learning", "学习"), [80, 80, 80, 80, 80, 80, 0, 0, 160, 80, 80, 80]), (p("Other", "其他支出"), [150] * 12)]
    put, ws = s.put, s.ws
    s.band("A1:P3", fill=NAVY)
    put("B2", p("Annual budget", "年度预算明细"), 18, True, WHITE, NAVY)
    ws.row_dimensions[2].height = 28
    put("B4", p("Type your own amounts in the white cells. Totals and charts update by themselves.", "在白色单元格填写金额，合计和图表会自动更新。"), 9, color=MUTED)
    ws.row_dimensions[4].height = 24

    def section(top, title, rows, accent):
        for i, label in enumerate([title, *months, p("Total", "合计")]):
            put(f"{col(i + 2)}{top}", label, 10, True, WHITE, accent, h="left" if i == 0 else "right", indent=1 if i == 0 else 0)
        ws.row_dimensions[top].height = 23
        for r, (label, values) in enumerate(rows, top + 1):
            put(f"B{r}", label, line=LINE, indent=1)
            for i, value in enumerate(values):
                put(f"{col(i + 3)}{r}", value * k, fmt=cur, line=LINE, h="right")
            put(f"O{r}", f"=SUM(C{r}:N{r})", bold=True, fmt=cur, fill=SOFT, line=LINE, h="right")
            ws.row_dimensions[r].height = 20
        end = top + len(rows) + 1
        put(f"B{end}", p("Total", "合计"), bold=True, fill=SOFT, indent=1)
        for i in range(13):
            c = col(i + 3)
            put(f"{c}{end}", f"=SUM({c}{top + 1}:{c}{end - 1})", bold=True, fmt=cur, fill=SOFT, h="right")
        ws.row_dimensions[end].height = 22
        return end

    inc = section(6, p("Income", "收入"), income, TEAL)
    exp = section(inc + 2, p("Expenses", "支出"), costs, CORAL)
    net = exp + 2
    put(f"B{net}", p("Left over", "结余"), 11, True, WHITE, NAVY, indent=1)
    for i in range(13):
        c = col(i + 3)
        put(f"{c}{net}", f"={c}{inc}-{c}{exp}", 10, True, WHITE, NAVY, cur, "right")
    ws.row_dimensions[net].height = 26
    ws.freeze_panes = "C7"
    s.print_setup(f"A1:P{net + 1}", True, lang)

    ows, put, ref = o.ws, o.put, f"'{plan_name}'!"
    o.band("A1:L3", fill=NAVY)
    put("B2", p("Budget overview", "年度预算总览"), 18, True, WHITE, NAVY)
    ows.row_dimensions[2].height = 28
    cards = ((2, p("Income", "全年收入"), f"={ref}O{inc}", TEAL, cur), (4, p("Expenses", "全年支出"), f"={ref}O{exp}", CORAL, cur),
             (6, p("Left over", "全年结余"), f"={ref}O{net}", BLUE, cur), (8, p("Savings rate", "储蓄率"), f"=IF({ref}O{inc}=0,0,{ref}O{net}/{ref}O{inc})", AMBER, "0.0%"),
             (10, p("Monthly average cost", "月均支出"), f"={ref}O{exp}/12", NAVY, cur))
    for c, label, formula, accent, fmt in cards:
        a, b = col(c), col(c + 1)
        o.band(f"{a}5:{b}7", fill=SOFT)
        for x in (a, b):
            ows[f"{x}5"].border = Border(top=Side("thick", color=accent))
        ows.merge_cells(f"{a}5:{b}5")
        ows.merge_cells(f"{a}6:{b}6")
        put(f"{a}5", label, 9, color=MUTED, fill=SOFT, indent=1)
        put(f"{a}6", formula, 17, True, INK, SOFT, fmt, "left", indent=1)
    ows.row_dimensions[5].height, ows.row_dimensions[6].height, ows.row_dimensions[7].height = 24, 30, 6

    bars = tidy(BarChart(), 14.6, 8.2)
    bars.title, bars.type, bars.gapWidth, bars.overlap = chart_title(lang, p("Income and expenses by month", "每月收入与支出")), "col", 60, -5
    for row, color, name in ((inc, TEAL, p("Income", "收入")), (exp, CORAL, p("Expenses", "支出"))):
        bars.add_data(Reference(ws, min_col=3, max_col=14, min_row=row), from_rows=True, titles_from_data=False)
        series = bars.series[-1]
        series.tx = SeriesLabel(v=name)
        paint(series, color)
    bars.set_categories(Reference(ws, min_col=3, max_col=14, min_row=6))
    bars.legend.position, bars.legend.txPr = "b", chart_text(lang)
    plain_axes(bars, lang)
    ows.add_chart(bars, "B9")

    ring = tidy(DoughnutChart(), 9.9, 8.2)
    ring.title, ring.holeSize = chart_title(lang, p("Where the money goes", "支出构成")), 58
    ring.add_data(Reference(ws, min_col=15, min_row=inc + 3, max_row=exp - 1), titles_from_data=False)
    ring.set_categories(Reference(ws, min_col=2, min_row=inc + 3, max_row=exp - 1))
    for i, color in enumerate((NAVY, BLUE, TEAL, "63B7AF", AMBER, CORAL, "9B8BD0", "A9B4C2")):
        point = DataPoint(idx=i)
        point.graphicalProperties.solidFill = color
        ring.series[0].dPt.append(point)
    ring.legend.position = "r"
    ring.legend.txPr = chart_text(lang)
    ows.add_chart(ring, "H9")
    o.print_setup("A1:L27", True, lang)
    book.save(OUT / f"annual-budget-{lang}.xlsx")


def project(lang):
    p = lambda en, zh: pick(lang, en, zh)
    book = new_book(lang, p("Project plan", "项目计划表"))
    days, start_col, first = 70, 9, 9
    s = Sheet(book, p("Plan", "计划"), lang, [2, 34, 14, 12, 8, 12, 13, 12] + [2.6] * days)
    put, ws = s.put, s.ws
    last = first + 23
    end_col = col(start_col + days - 1)
    s.band(f"A1:{end_col}3", fill=NAVY)
    put("B2", p("Project name", "项目名称"), 18, True, WHITE, NAVY)
    ws.row_dimensions[2].height = 28
    put("B5", p("Project start", "项目开始日期"), color=MUTED)
    put("C5", date(2027, 1, 4), bold=True, fmt="yyyy-mm-dd", h="left")
    put("D5", p("Progress", "总进度"), color=MUTED, h="right")
    put("E5", f"=IFERROR(SUMPRODUCT(E{first}:E{last},G{first}:G{last})/SUM(E{first}:E{last}),0)", 12, True, TEAL, fmt="0%", h="left")
    put("F5", p("Finish", "预计完成"), color=MUTED, h="right")
    put("G5", f"=MAX(F{first}:F{last})", bold=True, fmt="yyyy-mm-dd", h="left")
    heads = p(("Task", "Owner", "Start", "Days", "End", "Done", "Status"), ("任务", "负责人", "开始", "天数", "结束", "完成度", "状态"))
    for i, label in enumerate(heads):
        put(f"{col(i + 2)}8", label, 10, True, WHITE, TEAL, h="left" if i < 2 else "center", indent=1 if i == 0 else 0)
    ws.row_dimensions[8].height = 24
    for d in range(days):
        c = col(start_col + d)
        put(f"{c}8", "=$C$5" if d == 0 else f"={col(start_col + d - 1)}8+1", 6, color=WHITE, fill=TEAL, fmt="d", h="center")
        if d % 7 == 0:
            ws.merge_cells(f"{c}7:{col(start_col + d + 6)}7")
            put(f"{c}7", f"={c}8", 8, True, MUTED, fmt="yyyy-mm-dd", h="left")
    phases = p([("Discovery", [("Interviews with users", "Maya", 0, 5, 1), ("Requirements", "Maya", 4, 6, 1)]),
                ("Design", [("Wireframes", "Leo", 9, 7, .8), ("Visual design", "Leo", 15, 10, .4), ("Design review", "Team", 25, 2, 0)]),
                ("Build", [("Front end", "Sam", 24, 18, .1), ("Back end", "Ivy", 24, 21, 0), ("Integration", "Sam", 44, 7, 0)]),
                ("Launch", [("Testing", "Ivy", 50, 9, 0), ("Training and documents", "Maya", 54, 7, 0), ("Go live", "Team", 63, 1, 0)])],
               [("调研", [("用户访谈", "王敏", 0, 5, 1), ("需求文档", "王敏", 4, 6, 1)]),
                ("设计", [("线框图", "李想", 9, 7, .8), ("视觉设计", "李想", 15, 10, .4), ("设计评审", "全员", 25, 2, 0)]),
                ("开发", [("前端开发", "陈晨", 24, 18, .1), ("后端开发", "周航", 24, 21, 0), ("联调", "陈晨", 44, 7, 0)]),
                ("上线", [("测试", "周航", 50, 9, 0), ("培训与文档", "王敏", 54, 7, 0), ("正式上线", "全员", 63, 1, 0)])])
    states = p(("Done", "In progress", "Late", "Not started"), ("已完成", "进行中", "已延期", "未开始"))
    row = first
    grid = Side("hair", color=LINE)

    def line_cells(r):
        for d in range(days):
            ws[f"{col(start_col + d)}{r}"].border = Border(left=Side("thin", color=LINE) if d % 7 == 0 else None, bottom=grid)

    for phase, tasks in phases:
        s.band(f"B{row}:H{row}", fill=SOFT, line=LINE)
        put(f"B{row}", phase, bold=True, color=NAVY, fill=SOFT, line=LINE)
        line_cells(row)
        ws.row_dimensions[row].height = 21
        row += 1
        for name, owner, offset, length, done in tasks:
            put(f"B{row}", name, line=LINE, indent=2)
            put(f"C{row}", owner, line=LINE)
            put(f"D{row}", f"=$C$5+{offset}", fmt="mm-dd", line=LINE, h="center")
            put(f"E{row}", length, line=LINE, h="center")
            put(f"G{row}", done, fmt="0%", line=LINE, h="center")
            row += 1
    for r in range(first, last + 1):
        if ws[f"B{r}"].fill.fgColor.rgb.endswith(SOFT) and ws[f"B{r}"].value:
            continue
        if r >= row:
            for c in "BCDEG":
                put(f"{c}{r}", line=LINE, h="center" if c in "DEG" else None, fmt={"D": "mm-dd", "G": "0%"}.get(c), indent=2 if c == "B" else 0)
        put(f"F{r}", f'=IF(OR(D{r}="",E{r}=""),"",D{r}+E{r}-1)', fmt="mm-dd", line=LINE, h="center")
        put(f"H{r}", f'=IF(E{r}="","",IF(G{r}>=1,"{states[0]}",IF(F{r}<TODAY(),"{states[2]}",IF(OR(G{r}>0,D{r}<=TODAY()),"{states[1]}","{states[3]}"))))', 9, line=LINE, h="center")
        line_cells(r)
        ws.row_dimensions[r].height = 20
    a, bars = col(start_col), f"{col(start_col)}{first}:{end_col}{last}"
    span = f"AND($E{first}<>\"\",{a}$8>=$D{first},{a}$8<=$F{first})"
    done = f"AND($E{first}<>\"\",$G{first}>0,{a}$8>=$D{first},{a}$8<$D{first}+ROUND($E{first}*$G{first},0))"
    for formula, color in ((f"{a}$8=TODAY()", CORAL), (done, TEAL), (span, "A9D5D3")):
        ws.conditional_formatting.add(bars, FormulaRule(formula=[formula], fill=PatternFill("solid", bgColor=color, fgColor=color), stopIfTrue=True))
    for text, color in zip(states, (TEAL, BLUE, CORAL, MUTED)):
        ws.conditional_formatting.add(f"H{first}:H{last}", FormulaRule(formula=[f'$H{first}="{text}"'], font=Font(color=color, bold=True)))
    ws.conditional_formatting.add(f"G{first}:G{last}", DataBarRule("num", 0, "num", 1, color="A9D5D3"))
    percent = DataValidation("decimal", "between", 0, 1, allow_blank=True)
    ws.add_data_validation(percent)
    percent.add(f"G{first}:G{last}")
    put(f"B{last + 2}", p("Fill in start, days and done. The end date, status and chart work themselves out.", "填写开始日期、天数和完成度，结束日期、状态和甘特图会自动更新。"), 9, color=MUTED)
    ws.freeze_panes = f"C{first}"
    s.print_setup(f"A1:{end_col}{last + 2}", True, lang)
    book.save(OUT / f"project-plan-{lang}.xlsx")


def build(lang):
    invoice(lang)
    budget(lang)
    project(lang)
