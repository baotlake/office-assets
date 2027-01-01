"""Eight more workbooks, on the helpers of sheets.py."""
from datetime import date, time

from openpyxl.chart import BarChart, DoughnutChart, Reference
from openpyxl.chart.series import DataPoint, SeriesLabel
from openpyxl.formatting.rule import DataBarRule, FormulaRule
from openpyxl.styles import Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as col
from openpyxl.worksheet.datavalidation import DataValidation

from common import AMBER, BLUE, CORAL, INK, LINE, MUTED, NAVY, OUT, SOFT, TEAL, WHITE, pick
from sheets import Sheet, chart_text, chart_title, money, new_book, paint, plain_axes, tidy, whole_money

GREEN, PLUM, FOREST = "2E8B57", "5B3A8E", "1E4D3B"


def header(s, end, title, note, color=NAVY):
    """The coloured band on top, and one line on how to use the sheet."""
    s.band(f"A1:{end}3", fill=color)
    s.put("B2", title, 18, True, WHITE, color)
    s.ws.row_dimensions[2].height = 28
    s.put("B4", note, 9, color=MUTED)
    s.ws.row_dimensions[4].height = 24


def heads(s, row, labels, color, aligns, first=2):
    for i, (label, h) in enumerate(zip(labels, aligns)):
        s.put(f"{col(first + i)}{row}", label, 10, True, WHITE, color, h=h, indent=1 if h == "left" else 0)
    s.ws.row_dimensions[row].height = 24


def cards(s, row, items, width=2):
    """Key figures: (first column, label, formula, colour, format)."""
    for c, label, formula, accent, fmt in items:
        a, b = col(c), col(c + width - 1)
        s.band(f"{a}{row}:{b}{row + 1}", fill=SOFT)
        for x in range(c, c + width):
            s.ws[f"{col(x)}{row}"].border = Border(top=Side("thick", color=accent))
        if width > 1:
            s.ws.merge_cells(f"{a}{row}:{b}{row}")
            s.ws.merge_cells(f"{a}{row + 1}:{b}{row + 1}")
        s.put(f"{a}{row}", label, 9, color=MUTED, fill=SOFT, indent=1)
        s.put(f"{a}{row + 1}", formula, 17, True, INK, SOFT, fmt, "left", indent=1)
    s.ws.row_dimensions[row].height, s.ws.row_dimensions[row + 1].height = 24, 34


def choices(ws, cells, source):
    rule = DataValidation("list", formula1=source, allow_blank=True)
    ws.add_data_validation(rule)
    rule.add(cells)


def tint(ws, cells, formula, color=None, fill=None):
    ws.conditional_formatting.add(cells, FormulaRule(
        formula=[formula], font=Font(color=color, bold=True) if color else None,
        fill=PatternFill("solid", bgColor=fill, fgColor=fill) if fill else None))


def quoted(name):
    return f"'{name}'!"


def ring_chart(lang, title, ws, labels, values, rows, colors, size):
    ring = tidy(DoughnutChart(), *size)
    ring.title, ring.holeSize = chart_title(lang, title), 58
    ring.add_data(Reference(ws, min_col=values, min_row=rows[0], max_row=rows[1]), titles_from_data=False)
    ring.set_categories(Reference(ws, min_col=labels, min_row=rows[0], max_row=rows[1]))
    for i, color in enumerate(colors):
        point = DataPoint(idx=i)
        point.graphicalProperties.solidFill = color
        ring.series[0].dPt.append(point)
    ring.legend.position, ring.legend.txPr = "r", chart_text(lang)
    return ring


def expense_tracker(lang):
    p, cur = (lambda en, zh: pick(lang, en, zh)), money(lang)
    book = new_book(lang, p("Expense tracker", "日常记账本"))
    log_name = p("Entries", "流水")
    o = Sheet(book, p("Summary", "汇总"), lang, [2] + [13] * 9 + [2])
    s = Sheet(book, log_name, lang, [2, 14, 30, 18, 15, 16, 24, 2])
    cats = p(["Groceries", "Eating out", "Transport", "Home", "Health", "Fun", "Other"], ["买菜日用", "外出就餐", "交通", "居家", "医疗", "娱乐", "其他"])
    pays = p(["Card", "Cash", "Transfer"], ["微信", "支付宝", "银行卡", "现金"])
    header(s, "H", p("Entries", "记账流水"), p("One line for each expense. Pick the category and payment from the list.", "每笔支出一行，类别和付款方式可从下拉列表选择。"), FOREST)
    heads(s, 6, p(("Date", "What", "Category", "Paid with", "Amount", "Note"), ("日期", "内容", "类别", "付款方式", "金额", "备注")), GREEN, ["left"] * 6)
    what = p(["Weekly shop", "Lunch with Sam", "Train ticket", "Light bulbs", "Pharmacy", "Cinema", "Birthday card", "Market", "Coffee", "Fuel", "Dinner", "Water filter", "Vitamins", "Concert"],
             ["超市采购", "同事聚餐", "高铁票", "灯泡", "药店", "电影票", "生日贺卡", "菜市场", "咖啡", "加油", "晚餐", "净水滤芯", "维生素", "演唱会"])
    order = (0, 1, 2, 3, 4, 5, 6, 0, 1, 2, 1, 3, 4, 5)
    amounts = p((84.2, 23.5, 41, 18.9, 12.4, 26, 5.5, 47.3, 4.8, 52, 38.6, 29, 16.7, 68), (236.5, 88, 314, 45, 62.8, 90, 12, 158.6, 32, 350, 126, 99, 79, 480))
    row = 7
    for month in range(1, 7):
        for i, value in enumerate(amounts):
            if (i * month) % 5 == 4:
                continue
            day = 1 + (i * 2 + month) % 28
            factor = 1 + ((i * 7 + month * 3) % 9 - 4) / 20
            for c, v, fmt, h in (("B", date(2027, month, day), "yyyy-mm-dd", "center"), ("C", what[i], None, "left"), ("D", cats[order[i]], None, "left"),
                                 ("E", pays[(i + month) % len(pays)], None, "left"), ("F", round(value * factor, 1), cur, "right"), ("G", None, None, "left")):
                s.put(f"{c}{row}", v, fmt=fmt, line=LINE, h=h, indent=1 if h == "left" else 0)
            row += 1
    for r in range(row, 307):
        for c, fmt, h in (("B", "yyyy-mm-dd", "center"), ("C", None, "left"), ("D", None, "left"), ("E", None, "left"), ("F", cur, "right"), ("G", None, "left")):
            s.put(f"{c}{r}", fmt=fmt, line=LINE, h=h, indent=1 if h == "left" else 0)
    for r in range(7, 307):
        s.ws.row_dimensions[r].height = 19
    choices(s.ws, "D7:D306", '"' + ",".join(cats) + '"')
    choices(s.ws, "E7:E306", '"' + ",".join(pays) + '"')
    s.ws.freeze_panes, s.ws.auto_filter.ref = "B7", "B6:G306"
    s.print_setup("A1:H306", lang=lang)

    ref = quoted(log_name)
    dates, kinds, sums = (f"{ref}${c}$7:${c}$306" for c in "BDF")
    put = o.put
    header(o, "K", p("Spending summary", "支出汇总"), p("Change the year here. Everything else comes from the entries.", "在右侧修改年份，其余数字都来自流水。"), FOREST)
    put("I4", p("Year", "年份"), color=MUTED, h="right")
    put("J4", 2027, 12, True, GREEN, h="center", fmt="0")
    top, months = 24, p("Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split(), [f"{i} 月" for i in range(1, 13)])
    o.ws.column_dimensions["B"].width = 11
    for i, label in enumerate([p("Month", "月份"), *cats, p("Total", "合计")]):
        put(f"{col(i + 2)}{top}", label, 9, True, WHITE, GREEN, h="left" if i == 0 else "right", indent=1 if i == 0 else 0)
    for m in range(12):
        r = top + 1 + m
        put(f"B{r}", months[m], line=LINE, indent=1)
        for i in range(len(cats)):
            c = col(i + 3)
            put(f"{c}{r}", f"=SUMIFS({sums},{kinds},{c}${top},{dates},\">=\"&DATE($J$4,{m + 1},1),{dates},\"<\"&DATE($J$4,{m + 2},1))", fmt='#,##0;-#,##0;"–"', line=LINE, h="right")
        put(f"J{r}", f"=SUM(C{r}:I{r})", bold=True, fmt="#,##0", fill=SOFT, line=LINE, h="right")
        o.ws.row_dimensions[r].height = 20
    end = top + 13
    put(f"B{end}", p("Total", "合计"), bold=True, fill=SOFT, indent=1)
    for i in range(8):
        c = col(i + 3)
        put(f"{c}{end}", f"=SUM({c}{top + 1}:{c}{end - 1})", bold=True, fmt="#,##0", fill=SOFT, h="right")
    used = f'COUNTIF(J{top + 1}:J{end - 1},">0")'
    cards(o, 6, ((2, p("Spent this year", "全年支出"), f"=J{end}", GREEN, cur), (5, p("Average month", "月均支出"), f"=IF({used}=0,0,J{end}/{used})", BLUE, cur),
                 (8, p("Largest category", "最大支出类别"), f"=IF(J{end}=0,\"\",INDEX(C{top}:I{top},MATCH(MAX(C{end}:I{end}),C{end}:I{end},0)))", AMBER, "General")), 3)
    bars = tidy(BarChart(), 11.5, 7.3)
    bars.title, bars.type, bars.gapWidth, bars.legend = chart_title(lang, p("Spending by month", "每月支出")), "col", 50, None
    bars.add_data(Reference(o.ws, min_col=10, min_row=top + 1, max_row=end - 1), titles_from_data=False)
    bars.set_categories(Reference(o.ws, min_col=2, min_row=top + 1, max_row=end - 1))
    paint(bars.series[0], GREEN)
    plain_axes(bars, lang)
    o.ws.add_chart(bars, "B9")
    ranked = tidy(BarChart(), 9.6, 7.3)
    ranked.title, ranked.type, ranked.gapWidth, ranked.legend = chart_title(lang, p("By category", "按类别")), "bar", 40, None
    ranked.add_data(Reference(o.ws, min_col=3, max_col=9, min_row=end), from_rows=True, titles_from_data=False)
    ranked.set_categories(Reference(o.ws, min_col=3, max_col=9, min_row=top))
    paint(ranked.series[0], AMBER)
    plain_axes(ranked, lang)
    ranked.x_axis.axPos, ranked.y_axis.axPos, ranked.x_axis.scaling.orientation = "l", "b", "maxMin"
    ranked.y_axis.crosses = "max"
    o.ws.add_chart(ranked, "G9")
    o.print_setup(f"A1:K{end + 1}", True, lang)
    book.save(OUT / f"expense-tracker-{lang}.xlsx")


def inventory(lang):
    p, cur = (lambda en, zh: pick(lang, en, zh)), money(lang)
    book = new_book(lang, p("Inventory", "库存管理表"))
    s = Sheet(book, p("Stock", "库存"), lang, [2, 13, 30, 14, 14, 12, 14, 16, 14, 16, 15, 2])
    put, first, last = s.put, 10, 109
    header(s, "L", p("Inventory", "库存管理表"), p("Type the quantity received and sold. Stock, value and status update by themselves.", "填写入库和出库数量，库存、金额和状态会自动更新。"), "4A2C12")
    rng = lambda c: f"{c}{first}:{c}{last}"
    low, out, fine = p(("Order now", "Out of stock", "In stock"), ("需补货", "已缺货", "正常"))
    cards(s, 6, ((2, p("Products", "商品种类"), f"=COUNTA({rng('C')})", "8A5A2B", "0"), (4, p("Units in stock", "库存总数"), f"=SUM({rng('G')})", TEAL, "#,##0"),
                 (6, p("Stock value", "库存金额"), f"=SUM({rng('J')})", BLUE, whole_money(lang)), (8, p("To order", "需补货"), f'=COUNTIF({rng("K")},"{low}")', AMBER, "0"),
                 (10, p("Out of stock", "已缺货"), f'=COUNTIF({rng("K")},"{out}")', CORAL, "0")))
    heads(s, 9, p(("Code", "Product", "Location", "Received", "Sold", "In stock", "Order below", "Unit cost", "Value", "Status"),
                  ("编号", "商品名称", "库位", "入库", "出库", "库存", "补货线", "单价", "金额", "状态")), "8A5A2B", ["left"] * 10)
    items = p([("Oak desk, 140 cm", "A-01", 60, 38, 10, 189), ("Office chair, grey", "A-02", 120, 104, 20, 129), ("Desk lamp", "B-01", 200, 141, 30, 34.5), ("Monitor arm", "B-02", 90, 90, 15, 62),
               ("Cable tray", "B-03", 300, 212, 40, 9.8), ("Whiteboard, 90 x 120", "C-01", 45, 21, 10, 74), ("Notebook, A5", "C-02", 800, 655, 150, 3.2), ("Shelf unit", "A-03", 50, 29, 8, 96),
               ("Foot rest", "B-04", 70, 48, 15, 28), ("Coat stand", "A-04", 40, 26, 10, 41), ("Desk mat", "C-03", 150, 150, 25, 17.5), ("Paper bin", "C-04", 110, 63, 20, 12)],
              [("橡木书桌 140 cm", "A-01", 60, 38, 10, 980), ("办公椅（灰）", "A-02", 120, 104, 20, 620), ("台灯", "B-01", 200, 141, 30, 158), ("显示器支架", "B-02", 90, 90, 15, 260),
               ("理线槽", "B-03", 300, 212, 40, 39), ("白板 90 x 120", "C-01", 45, 21, 10, 320), ("笔记本 A5", "C-02", 800, 655, 150, 12.5), ("置物架", "A-03", 50, 29, 8, 430),
               ("脚踏", "B-04", 70, 48, 15, 118), ("衣帽架", "A-04", 40, 26, 10, 175), ("桌垫", "C-03", 150, 150, 25, 69), ("废纸篓", "C-04", 110, 63, 20, 35)])
    for r in range(first, last + 1):
        item = items[r - first] if r - first < len(items) else (None,) * 6
        name, place, got, sold, limit, cost = item
        for c, v, fmt, h in (("B", f"SKU-{r - first + 1:03}" if name else None, None, "left"), ("C", name, None, "left"), ("D", place, None, "left"), ("E", got, "#,##0", "right"), ("F", sold, "#,##0", "right"),
                             ("G", f'=IF(C{r}="","",E{r}-F{r})', "#,##0", "right"), ("H", limit, "#,##0", "right"), ("I", cost, cur, "right"), ("J", f'=IF(C{r}="","",G{r}*I{r})', cur, "right"),
                             ("K", f'=IF(C{r}="","",IF(G{r}<=0,"{out}",IF(G{r}<H{r},"{low}","{fine}")))', None, "center")):
            put(f"{c}{r}", v, fmt=fmt, line=LINE, h=h, bold=c == "G", indent=1 if h == "left" else 0)
        s.ws.row_dimensions[r].height = 21
    for text, color, fill in ((out, CORAL, "FBE4DE"), (low, "9A6410", "FDF1DA"), (fine, GREEN, "E3F3EA")):
        tint(s.ws, f"K{first}:K{last}", f'$K{first}="{text}"', color, fill)
    s.ws.freeze_panes, s.ws.auto_filter.ref = f"D{first}", f"B9:K{last}"
    s.ws.print_title_rows = "9:9"
    s.print_setup(f"A1:L{last}", True, lang)
    book.save(OUT / f"inventory-{lang}.xlsx")


def sales_dashboard(lang):
    p, cur = (lambda en, zh: pick(lang, en, zh)), whole_money(lang)
    book = new_book(lang, p("Sales dashboard", "销售数据看板"))
    data_name = p("Data", "数据")
    o = Sheet(book, p("Dashboard", "看板"), lang, [2] + [12.5] * 12 + [2])
    s = Sheet(book, data_name, lang, [2, 14, 16, 22, 18, 12, 14, 16, 2])
    regions = p(["North", "South", "East", "West"], ["华北", "华南", "华东", "西南"])
    goods = p([("Standard plan", 240), ("Pro plan", 560), ("Training", 380), ("Support", 150), ("Hardware", 720)], [("标准版", 1680), ("专业版", 3920), ("培训服务", 2600), ("技术支持", 980), ("硬件设备", 5200)])
    people = p(["Maya", "Leo", "Ivy", "Sam"], ["王敏", "李想", "周航", "陈晨"])
    header(s, "I", p("Sales data", "销售数据"), p("Add a line for each sale. The dashboard reads the first 1,000 lines.", "每笔销售一行，看板统计前 1,000 行。"), PLUM)
    heads(s, 6, p(("Date", "Region", "Product", "Seller", "Units", "Price", "Revenue"), ("日期", "区域", "产品", "销售", "数量", "单价", "销售额")), PLUM, ["left"] * 7)
    seed, r = 7, 7
    for month in range(1, 13):
        for _ in range(16 + month // 2):
            seed = (seed * 1103515245 + 12345) % 2 ** 31
            a, b, c, e = seed >> 8 & 255, seed >> 12 & 255, seed >> 16 & 255, seed >> 20 & 255
            name, price = goods[min(4, (a * 7 // 256) % 5)]
            region = (0, 0, 1, 2, 2, 2, 3)[b * 7 // 256]
            values = (date(2027, month, 1 + c * 28 // 256), regions[region], name, people[(region + e // 128) % 4], 2 + e * 9 // 256 + month // 4, price, f'=F{r}*G{r}')
            for x, v, fmt, h in zip("BCDEFGH", values, ("yyyy-mm-dd", None, None, None, "#,##0", cur, cur), ("center", "left", "left", "left", "right", "right", "right")):
                s.put(f"{x}{r}", v, fmt=fmt, line=LINE, h=h, indent=1 if h == "left" else 0)
            r += 1
    choices(s.ws, "C7:C1006", '"' + ",".join(regions) + '"')
    choices(s.ws, "D7:D1006", '"' + ",".join(g for g, _ in goods) + '"')
    s.ws.freeze_panes, s.ws.auto_filter.ref = "B7", "B6:H1006"
    s.print_setup(f"A1:I{r}", lang=lang)

    ref, put, ws = quoted(data_name), o.put, o.ws
    days, areas, names, sellers, units, revenue = (f"{ref}${c}$7:${c}$1006" for c in "BCDEFH")
    header(o, "N", p("Sales dashboard", "销售数据看板"), p("Change the year on the right. All figures come from the data sheet.", "右侧可修改年份，所有数字来自“数据”工作表。"), PLUM)
    put("L4", p("Year", "年份"), color=MUTED, h="right")
    put("M4", 2027, 12, True, PLUM, h="center", fmt="0")
    span = f'{days},">="&DATE($M$4,1,1),{days},"<"&DATE($M$4+1,1,1)'
    t = 42  # the tables behind the charts
    months = p("Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split(), [f"{i} 月" for i in range(1, 13)])
    heads(o, t, p(("Month", "Revenue", "Target"), ("月份", "销售额", "目标")), PLUM, ("left", "right", "right"))
    goal = p(38000, 262000)
    for m in range(12):
        q = t + 1 + m
        put(f"B{q}", months[m], line=LINE, indent=1)
        put(f"C{q}", f'=SUMIFS({revenue},{days},">="&DATE($M$4,{m + 1},1),{days},"<"&DATE($M$4,{m + 2},1))', fmt=cur, line=LINE, h="right")
        put(f"D{q}", goal + m * goal // 25, fmt=cur, line=LINE, h="right", color=BLUE)

    def group(first, label, options, source):
        a, b = col(first), col(first + 1)
        heads(o, t, (label, p("Revenue", "销售额")), PLUM, ("left", "right"), first)
        for i, option in enumerate(options):
            q = t + 1 + i
            put(f"{a}{q}", option, line=LINE, indent=1)
            put(f"{b}{q}", f"=SUMIFS({revenue},{source},{a}{q},{span})", fmt=cur, line=LINE, h="right")

    group(6, p("Product", "产品"), [g for g, _ in goods], names)
    group(9, p("Region", "区域"), regions, areas)
    group(12, p("Seller", "销售"), people, sellers)
    total, target = f"SUM(C{t + 1}:C{t + 12})", f"SUM(D{t + 1}:D{t + 12})"
    cards(o, 6, ((2, p("Revenue", "全年销售额"), f"={total}", PLUM, cur), (5, p("Units sold", "销售数量"), f"=SUMIFS({units},{span})", TEAL, "#,##0"),
                 (8, p("Against target", "目标完成率"), f"=IF({target}=0,0,{total}/{target})", BLUE, "0%"),
                 (11, p("Best month", "最佳月份"), f"=INDEX(B{t + 1}:B{t + 12},MATCH(MAX(C{t + 1}:C{t + 12}),C{t + 1}:C{t + 12},0))", AMBER, "General")), 3)

    bars = tidy(BarChart(), 18.0, 7.6)
    bars.title, bars.type, bars.gapWidth = chart_title(lang, p("Revenue and target by month", "每月销售额与目标")), "col", 50
    for c, name, color in ((3, p("Revenue", "销售额"), PLUM), (4, p("Target", "目标"), "CFC4E3")):
        bars.add_data(Reference(ws, min_col=c, min_row=t + 1, max_row=t + 12), titles_from_data=False)
        bars.series[-1].tx = SeriesLabel(v=name)
        paint(bars.series[-1], color)
    bars.set_categories(Reference(ws, min_col=2, min_row=t + 1, max_row=t + 12))
    bars.overlap, bars.legend.position, bars.legend.txPr = -5, "b", chart_text(lang)
    plain_axes(bars, lang)
    ws.add_chart(bars, "B9")
    ws.add_chart(ring_chart(lang, p("By region", "按区域"), ws, 9, 10, (t + 1, t + 4), (PLUM, TEAL, AMBER, CORAL), (9.2, 7.6)), "J9")
    for spot, first, n, name, color, w in (("B25", 6, 5, p("By product", "按产品"), TEAL, 13.5), ("H25", 12, 4, p("By seller", "按销售人员"), BLUE, 13.7)):
        flat = tidy(BarChart(), w, 7.2)
        flat.title, flat.type, flat.gapWidth, flat.legend = chart_title(lang, name), "bar", 45, None
        flat.add_data(Reference(ws, min_col=first + 1, min_row=t + 1, max_row=t + n), titles_from_data=False)
        flat.set_categories(Reference(ws, min_col=first, min_row=t + 1, max_row=t + n))
        paint(flat.series[0], color)
        plain_axes(flat, lang)
        flat.x_axis.axPos, flat.y_axis.axPos, flat.x_axis.scaling.orientation = "l", "b", "maxMin"
        flat.y_axis.crosses = "max"
        ws.add_chart(flat, spot)
    o.print_setup(f"A1:N{t + 13}", True, lang)
    book.save(OUT / f"sales-dashboard-{lang}.xlsx")


def calendar(lang):
    p = lambda en, zh: pick(lang, en, zh)
    book = new_book(lang, p("Year calendar", "年历"))
    s = Sheet(book, p("Calendar", "年历"), lang, [2] + ([4.4] * 7 + [2.4]) * 4 + [13, 22, 2])
    put, ws, accent = s.put, s.ws, "1D6F8A"
    end = col(36)
    s.band(f"A1:{end}3", fill="12455A")
    ws.merge_cells("B2:H2")
    put("B2", 2027, 26, True, WHITE, "12455A", "0", "left")
    put("J2", p("Type another year in this cell on the left. The whole calendar follows.", "修改左侧的年份，整本年历会自动更新。"), 9, color="C5DCE5", fill="12455A")
    ws.row_dimensions[2].height = 36
    weekdays = p("Mo Tu We Th Fr Sa Su".split(), list("一二三四五六日"))
    names = p("January February March April May June July August September October November December".split(), [f"{x}月" for x in "一 二 三 四 五 六 七 八 九 十 十一 十二".split()])
    for m in range(12):
        left, top = 2 + m % 4 * 8, 5 + m // 4 * 9
        ws.merge_cells(start_row=top, end_row=top, start_column=left, end_column=left + 6)
        put(f"{col(left)}{top}", names[m], 13, True, accent, h="left")
        ws.row_dimensions[top].height, ws.row_dimensions[top + 8].height = 26, 12
        start = f"(DATE($B$2,{m + 1},1)-WEEKDAY(DATE($B$2,{m + 1},1),2))"
        for d in range(7):
            put(f"{col(left + d)}{top + 1}", weekdays[d], 9, True, CORAL if d > 4 else MUTED, SOFT, h="center")
        for i in range(42):
            day = f"{start}+{i + 1}"
            put(f"{col(left + i % 7)}{top + 2 + i // 7}", f'=IF(MONTH({day})={m + 1},{day},"")', 10, color=CORAL if i % 7 > 4 else INK, fmt="d", h="center")
        for r in range(top + 1, top + 8):
            ws.row_dimensions[r].height = 19
    note = col(34)
    put(f"{note}5", p("Important dates", "重要日期"), 13, True, accent)
    plans = p([(date(2027, 1, 1), "New Year"), (date(2027, 3, 15), "Dentist"), (date(2027, 6, 12), "Family trip"), (date(2027, 9, 3), "Anniversary"), (date(2027, 12, 25), "Christmas")],
              [(date(2027, 1, 1), "元旦"), (date(2027, 3, 15), "体检"), (date(2027, 6, 12), "家庭旅行"), (date(2027, 9, 3), "纪念日"), (date(2027, 10, 1), "国庆节")])
    put(f"{col(35)}5")
    for i, r in enumerate(x for x in range(6, 32) if x % 9 not in (4, 5)):
        when, what = plans[i] if i < len(plans) else (None, None)
        put(f"{note}{r}", when, 9, True, accent, fmt="yyyy-mm-dd", h="left", line=LINE)
        put(f"{col(35)}{r}", what, line=LINE, h="left")
    for m in range(12):
        left, top = 2 + m % 4 * 8, 7 + m // 4 * 9
        a, cells = f"{col(left)}{top}", f"{col(left)}{top}:{col(left + 6)}{top + 5}"
        ws.conditional_formatting.add(cells, FormulaRule(formula=[f'AND({a}<>"",COUNTIF(${note}$6:${note}$31,{a})>0)'], font=Font(color=WHITE, bold=True), fill=PatternFill("solid", bgColor=accent, fgColor=accent)))
        ws.conditional_formatting.add(cells, FormulaRule(formula=[f'AND({a}<>"",{a}=TODAY())'], font=Font(color=INK, bold=True), fill=PatternFill("solid", bgColor="FBD38D", fgColor="FBD38D")))
    s.print_setup(f"A1:{end}32", True, lang)
    book.save(OUT / f"year-calendar-{lang}.xlsx")


def loan(lang):
    p, cur = (lambda en, zh: pick(lang, en, zh)), money(lang)
    book = new_book(lang, p("Loan calculator", "贷款计算器"))
    s = Sheet(book, p("Loan", "贷款"), lang, [2, 11, 15, 16, 16, 16, 18, 2, 15, 15, 15, 2])
    put, ws, first = s.put, s.ws, 27
    header(s, "L", p("Loan calculator", "贷款计算器（等额本息）"), p("Change the four blue figures. The plan covers up to 30 years.", "修改蓝色数字即可，还款计划最长支持 30 年。"))
    fields = ((6, p("Amount borrowed", "贷款金额"), p(250000, 1000000), whole_money(lang)), (7, p("Interest a year", "年利率"), p(.055, .035), "0.00%"), (8, p("Years", "贷款年限"), p(25, 30), "0"), (9, p("First payment", "首次还款日"), date(2027, 2, 1), "yyyy-mm-dd"))
    for r, label, value, fmt in fields:
        ws.merge_cells(f"B{r}:C{r}")
        for c in "BCD":
            put(f"{c}{r}", line=LINE)
        put(f"B{r}", label, 11, line=LINE)
        put(f"D{r}", value, 12, True, BLUE, "EEF4FF", fmt, "right", line=LINE)
        ws.row_dimensions[r].height = 25
    n, last = "($D$8*12)", first + 359
    put("F6", p("Monthly payment", "每月还款"), 10, color=MUTED, fill=SOFT, indent=1)
    put("G6", fill=SOFT)
    ws.merge_cells("F7:G7")
    s.band("F7:G7", fill=SOFT)
    put("F7", f"=IF($D$7=0,$D$6/{n},-PMT($D$7/12,{n},$D$6))", 22, True, NAVY, SOFT, cur, "left", indent=1)
    for r, label, formula, fmt in ((8, p("Total interest", "利息总额"), f"=SUM(E{first}:E{last})", cur), (9, p("Last payment", "还清日期"), f"=EDATE($D$9,{n}-1)", "yyyy-mm")):
        put(f"F{r}", label, color=MUTED, fill=SOFT, indent=1)
        put(f"G{r}", formula, 11, True, fill=SOFT, fmt=fmt, h="right")
    heads(s, first - 1, p(("No.", "Date", "Payment", "Interest", "Repaid", "Left to pay"), ("期数", "日期", "月供", "利息", "本金", "剩余本金")), TEAL, ("center", "center", *["right"] * 4))
    for r in range(first, last + 1):
        k = r - first + 1
        prev = "$D$6" if k == 1 else f"G{r - 1}"
        for c, f, fmt, h in (("B", f'=IF({k}<={n},{k},"")', "0", "center"), ("C", f'=IF(B{r}="","",EDATE($D$9,{k - 1}))', "yyyy-mm-dd", "center"), ("D", f'=IF(B{r}="","",$F$7)', cur, "right"),
                             ("E", f'=IF(B{r}="","",{prev}*$D$7/12)', cur, "right"), ("F", f'=IF(B{r}="","",D{r}-E{r})', cur, "right"), ("G", f'=IF(B{r}="","",MAX(0,{prev}-F{r}))', cur, "right")):
            put(f"{c}{r}", f, fmt=fmt, line=LINE, h=h)
    heads(s, 5, p(("Year", "Interest", "Repaid"), ("年份", "利息", "本金")), TEAL, ("center", "right", "right"), 9)
    for y in range(30):
        r, a = 6 + y, first + y * 12
        put(f"I{r}", f'=IF({y + 1}<=$D$8,{y + 1},"")', line=LINE, h="center")
        for c, source in (("J", "E"), ("K", "F")):
            put(f"{c}{r}", f'=IF(I{r}="","",SUM({source}{a}:{source}{a + 11}))', fmt="#,##0", line=LINE, h="right")
    area = tidy(BarChart(), 16.9, 7.2)
    area.title, area.type, area.grouping, area.overlap, area.gapWidth = chart_title(lang, p("What you pay each year", "每年还款构成")), "col", "stacked", 100, 25
    for c, name, color in ((11, p("Repaid", "本金"), TEAL), (10, p("Interest", "利息"), AMBER)):
        area.add_data(Reference(ws, min_col=c, min_row=6, max_row=35), titles_from_data=False)
        area.series[-1].tx = SeriesLabel(v=name)
        paint(area.series[-1], color)
    area.set_categories(Reference(ws, min_col=9, min_row=6, max_row=35))
    area.legend.position, area.legend.txPr = "b", chart_text(lang)
    plain_axes(area, lang)
    ws.add_chart(area, "B11")
    s.print_setup(f"A1:L{last}", lang=lang)
    book.save(OUT / f"loan-calculator-{lang}.xlsx")


def habits(lang):
    p = lambda en, zh: pick(lang, en, zh)
    book = new_book(lang, p("Habit tracker", "习惯打卡表"))
    s = Sheet(book, p("Month", "月度打卡"), lang, [2, 26] + [3.5] * 31 + [9, 9, 13, 2])
    put, ws, color, dark = s.put, s.ws, "D9537A", "6B2440"
    end, first, last = col(37), 8, 19
    s.band(f"A1:{end}3", fill=dark)
    put("B2", p("Habit tracker", "习惯打卡表"), 18, True, WHITE, dark)
    ws.row_dimensions[2].height = 28
    put("B5", p("First day of the month", "本月第一天"), color=MUTED)
    ws.merge_cells("C5:F5")
    put("C5", date(2027, 1, 1), 11, True, color, fmt="yyyy-mm-dd", h="left")
    put("H5", p("Type 1 on the days you did it", "完成当天填 1"), 9, color=MUTED)
    total, goal, rate = (col(x) for x in (34, 35, 36))
    day = lambda d: f"{col(2 + d)}$7"
    put("B7", p("Habit", "习惯"), 10, True, WHITE, color, indent=1)
    ws.row_dimensions[6].height, ws.row_dimensions[7].height = 16, 24
    letters = p('"M","T","W","T","F","S","S"', '"一","二","三","四","五","六","日"')
    for d in range(1, 32):
        c = col(2 + d)
        put(f"{c}7", "=$C$5" if d == 1 else f'=IF({col(1 + d)}7="","",IF(MONTH({col(1 + d)}7+1)=MONTH($C$5),{col(1 + d)}7+1,""))', 9, True, WHITE, color, "d", "center")
        put(f"{c}6", f'=IF({c}7="","",CHOOSE(WEEKDAY({c}7,2),{letters}))', 8, color=MUTED, h="center")
    for c, label in ((total, p("Days", "天数")), (goal, p("Goal", "目标")), (rate, p("Done", "完成率"))):
        put(f"{c}7", label, 10, True, WHITE, dark, h="center")
    rows = p([("Drink 8 glasses of water", 31), ("Walk 8,000 steps", 25), ("Read 20 pages", 20), ("In bed by 11 pm", 25), ("Stretch for 10 minutes", 20), ("No sugar", 15), ("Write in journal", 15), ("Call a friend", 8)],
             [("喝 8 杯水", 31), ("走 8,000 步", 25), ("读书 20 页", 20), ("23 点前睡觉", 25), ("拉伸 10 分钟", 20), ("不吃甜食", 15), ("写日记", 15), ("联系一位朋友", 8)])
    side = Side("thin", color=LINE)
    for r in range(first, last + 1):
        name, target = rows[r - first] if r - first < len(rows) else (None, None)
        put(f"B{r}", name, line=LINE, indent=1)
        for d in range(1, 32):
            k = r - first
            done = name and d <= 22 and (d * (k + 3) + k * k) % 31 < target * .9
            cell = put(f"{col(2 + d)}{r}", 1 if done else None, 9, fmt='"✓";;', h="center")
            cell.border = Border(left=side, right=side, top=side, bottom=side)
        a, b = f"C{r}", f"{col(33)}{r}"
        put(f"{total}{r}", f'=IF(B{r}="","",SUM({a}:{b}))', bold=True, line=LINE, h="center")
        put(f"{goal}{r}", target, line=LINE, h="center", color=BLUE)
        put(f"{rate}{r}", f'=IF(OR(B{r}="",{goal}{r}=""),"",MIN(1,{total}{r}/{goal}{r}))', fmt="0%", line=LINE, h="center")
        ws.row_dimensions[r].height = 22
    cells = f"C{first}:{col(33)}{last}"
    tint(ws, cells, f"C{first}=1", "FFFFFF", color)
    ws.conditional_formatting.add(cells, FormulaRule(formula=['C$7=""'], fill=PatternFill("solid", bgColor="ECECEF", fgColor="ECECEF")))
    ws.conditional_formatting.add(cells, FormulaRule(formula=["WEEKDAY(C$7,2)>5"], fill=PatternFill("solid", bgColor="FCF1F4", fgColor="FCF1F4")))
    ws.conditional_formatting.add(f"{rate}{first}:{rate}{last}", DataBarRule("num", 0, "num", 1, color="F3B6C8"))
    choices(ws, cells, '"1"')
    r = last + 1
    put(f"B{r}", p("Habits done that day", "当天完成数"), 9, color=MUTED, indent=1)
    for d in range(1, 32):
        c = col(2 + d)
        put(f"{c}{r}", f"=SUM({c}{first}:{c}{last})", 8, color=MUTED, fmt="0;;", h="center")
    bars = tidy(BarChart(), 29.5, 6.4)
    bars.title, bars.legend, bars.gapWidth = chart_title(lang, p("Habits done each day", "每天完成的习惯数")), None, 40
    bars.add_data(Reference(ws, min_col=3, max_col=33, min_row=r), from_rows=True, titles_from_data=False)
    bars.set_categories(Reference(ws, min_col=3, max_col=33, min_row=7))
    paint(bars.series[0], color)
    plain_axes(bars, lang, "0")
    bars.x_axis.number_format = "d"
    ws.add_chart(bars, f"B{r + 2}")
    ws.freeze_panes = f"C{first}"
    s.print_setup(f"A1:{end}{r + 16}", True, lang)
    book.save(OUT / f"habit-tracker-{lang}.xlsx")


def timesheet(lang):
    p, cur = (lambda en, zh: pick(lang, en, zh)), money(lang)
    book = new_book(lang, p("Timesheet", "工时考勤表"))
    s = Sheet(book, p("Timesheet", "工时表"), lang, [2, 15, 14, 12, 12, 13, 13, 13, 26, 2])
    put, ws, first, last = s.put, s.ws, 13, 43
    header(s, "J", p("Monthly timesheet", "月度工时考勤表"), p("Fill in start, end and break. Hours and overtime are worked out for you.", "填写上班、下班和休息时间，工时与加班自动计算。"), "1F3A5F")
    fields = ((6, p("Name", "姓名"), p("Your Name", "姓名")), (7, p("Department", "部门"), p("Operations", "运营部")), (8, p("First day of the month", "本月第一天"), date(2027, 1, 1)))
    for r, label, value in fields:
        put(f"B{r}", label, color=MUTED)
        put(f"D{r}", value, bold=True, fmt="yyyy-mm-dd" if r == 8 else None, h="left")
    for r, label, value, fmt in ((6, p("Hours in a normal day", "每日标准工时"), 8, "0.0"), (7, p("Pay per hour", "小时工资"), p(24, 60), cur), (8, p("Overtime rate", "加班倍率"), 1.5, "0.0")):
        ws.merge_cells(f"F{r}:G{r}")
        put(f"F{r}", label, color=MUTED, h="right")
        put(f"H{r}", value, bold=True, color=BLUE, fmt=fmt, h="right")
    heads(s, 12, p(("Date", "Day", "Start", "End", "Break (min)", "Hours", "Overtime", "Note"), ("日期", "星期", "上班", "下班", "休息（分钟）", "工时", "加班", "备注")), "2F5D8C", ("center", "center", "center", "center", "center", "right", "right", "left"))
    names = p('"Mon","Tue","Wed","Thu","Fri","Sat","Sun"', '"周一","周二","周三","周四","周五","周六","周日"')
    for r in range(first, last + 1):
        k = r - first
        weekday = (4 + k) % 7  # 1 January 2027 is a Friday
        filled = weekday < 5 and 0 < k < 22
        late = k % 6 == 3
        values = (f'=IF(MONTH($D$8+{k})=MONTH($D$8),$D$8+{k},"")', f'=IF(B{r}="","",CHOOSE(WEEKDAY(B{r},2),{names}))', time(9, 0) if filled else None, time(19, 30) if filled and late else time(18, 0) if filled else None, 60 if filled else None,
                  f'=IF(OR(D{r}="",E{r}=""),"",ROUND(MOD(E{r}-D{r},1)*24-F{r}/60,2))', f'=IF(G{r}="","",MAX(0,G{r}-$H$6))', p("Stock count", "库存盘点") if k == 20 else p("New Year's Day", "元旦") if k == 0 else None)
        for c, v, fmt, h in zip("BCDEFGHI", values, ("yyyy-mm-dd", None, "hh:mm", "hh:mm", "0", "0.00", "0.00", None), (*["center"] * 5, "right", "right", "left")):
            put(f"{c}{r}", v, fmt=fmt, line=LINE, h=h, bold=c == "G", indent=1 if h == "left" else 0)
        ws.row_dimensions[r].height = 19
    tint(ws, f"B{first}:I{last}", f'AND($B{first}<>"",WEEKDAY($B{first},2)>5)', None, "F1F4F8")
    tint(ws, f"H{first}:H{last}", f'AND(ISNUMBER($H{first}),$H{first}>0)', CORAL)
    hours, extra = f"SUM(G{first}:G{last})", f"SUM(H{first}:H{last})"
    cards(s, 10, ((2, p("Days worked", "出勤天数"), f"=COUNT(G{first}:G{last})", "2F5D8C", "0"), (4, p("Hours", "总工时"), f"={hours}", TEAL, "0.0"), (6, p("Overtime", "加班工时"), f"={extra}", CORAL, "0.0"),
                  (8, p("Pay", "应发工资"), f"=({hours}-{extra})*$H$7+{extra}*$H$7*$H$8", AMBER, cur)))
    put(f"B{last + 2}", p("Employee signature", "员工签字"), color=MUTED)
    put(f"F{last + 2}", p("Manager signature", "主管签字"), color=MUTED)
    for c in "DEHI":
        ws[f"{c}{last + 2}"].border = Border(bottom=Side("thin", color=MUTED))
    ws.freeze_panes = f"A{first}"
    s.print_setup(f"A1:J{last + 3}", lang=lang)
    book.save(OUT / f"timesheet-{lang}.xlsx")


def gradebook(lang):
    p = lambda en, zh: pick(lang, en, zh)
    book = new_book(lang, p("Gradebook", "学生成绩表"))
    s = Sheet(book, p("Grades", "成绩"), lang, [2, 8, 22] + [12] * 5 + [12, 10, 10, 2, 13, 12, 2])
    put, ws, first, last, color = s.put, s.ws, 11, 60, "3566A8"
    header(s, "O", p("Gradebook", "学生成绩表"), p("Type scores from 0 to 100. Change the weights in the blue row; they must add up to 100%.", "填写 0 至 100 分。蓝色一行为各项权重，合计应为 100%。"), "1E3F6F")
    work = p(["Homework", "Quiz 1", "Quiz 2", "Project", "Final exam"], ["平时作业", "测验一", "测验二", "课程项目", "期末考试"])
    heads(s, 9, [p("No.", "序号"), p("Student", "学生"), *work, p("Result", "总评"), p("Grade", "等级"), p("Rank", "名次")], color, ("center", "left", *["center"] * 8))
    put("C10", p("Weight", "权重"), 9, color=MUTED, indent=1, line=LINE, fill="EEF4FF")
    put("B10", fill="EEF4FF", line=LINE)
    for c, w in zip("DEFGH", (.2, .1, .1, .25, .35)):
        put(f"{c}10", w, bold=True, color=BLUE, fmt="0%", h="center", fill="EEF4FF", line=LINE)
    put("I10", "=SUM(D10:H10)", bold=True, fmt="0%", h="center", fill="EEF4FF", line=LINE)
    for c in "JK":
        put(f"{c}10", fill="EEF4FF", line=LINE)
    tint(ws, "I10", "ROUND($I$10,4)<>1", "FFFFFF", CORAL)
    students = p("Ava Brooks,Ben Carter,Chloe Diaz,Daniel Evans,Ella Foster,Finn Gray,Grace Hill,Henry Irwin,Isla Jones,Jack Kim,Kara Lopez,Liam Moore,Mia Nolan,Noah Owens,Olivia Price,Ryan Quinn".split(","),
                 "陈思远 丁雨桐 范子轩 高若溪 何俊杰 黄诗涵 李浩然 林小雅 刘宇航 马晓晴 孙嘉怡 王梓萱 吴明哲 徐静怡 杨博文 周子墨".split())
    limits = ((90, "A"), (80, "B"), (70, "C"), (60, "D"), (0, "F"))
    for r in range(first, last + 1):
        k = r - first
        name = students[k] if k < len(students) else None
        put(f"B{r}", f'=IF(C{r}="","",ROW()-{first - 1})', color=MUTED, line=LINE, h="center")
        put(f"C{r}", name, line=LINE, indent=1, h="left")
        for j, c in enumerate("DEFGH"):
            put(f"{c}{r}", 55 + (k * 37 + j * 13 + k * j * 7 + 20 * (k % 3)) % 44 if name else None, line=LINE, h="center", fmt="0")
        put(f"I{r}", f'=IF(OR(C{r}="",COUNT(D{r}:H{r})=0),"",SUMPRODUCT(D{r}:H{r},$D$10:$H$10))', bold=True, fmt="0.0", fill=SOFT, line=LINE, h="center")
        put(f"J{r}", f'=IF(I{r}="","",IF(I{r}>=$M$12,$N$12,IF(I{r}>=$M$13,$N$13,IF(I{r}>=$M$14,$N$14,IF(I{r}>=$M$15,$N$15,$N$16)))))', bold=True, line=LINE, h="center")
        put(f"K{r}", f'=IF(I{r}="","",RANK(I{r},$I${first}:$I${last}))', line=LINE, h="center")
        ws.row_dimensions[r].height = 20
    heads(s, 11, p(("From score", "Grade"), ("最低分", "等级")), color, ("center", "center"), 13)
    for i, (score, grade) in enumerate(limits):
        put(f"M{12 + i}", score, color=BLUE, bold=True, line=LINE, h="center")
        put(f"N{12 + i}", grade, bold=True, line=LINE, h="center")
    heads(s, 18, p(("Grade", "Students"), ("等级", "人数")), color, ("center", "center"), 13)
    for i in range(5):
        put(f"M{19 + i}", f"=N{12 + i}", line=LINE, h="center")
        put(f"N{19 + i}", f"=COUNTIF($J${first}:$J${last},M{19 + i})", line=LINE, h="center")
    ws.conditional_formatting.add(f"N19:N23", DataBarRule("num", 0, "max", None, color="A9C4EA"))
    for text, ink, fill in (("$N$12", GREEN, "E3F3EA"), ("$N$16", CORAL, "FBE4DE")):
        tint(ws, f"J{first}:J{last}", f'AND($J{first}<>"",$J{first}={text})', ink, fill)
    tint(ws, f"D{first}:H{last}", f'AND(ISNUMBER(D{first}),D{first}<60)', CORAL)
    score = DataValidation("decimal", "between", 0, 100, allow_blank=True)
    ws.add_data_validation(score)
    score.add(f"D{first}:H{last}")
    marks = f"I{first}:I{last}"
    cards(s, 6, ((2, p("Students", "学生人数"), f"=COUNTA(C{first}:C{last})", color, "0"), (4, p("Average", "平均分"), f'=IF(COUNT({marks})=0,"",AVERAGE({marks}))', TEAL, "0.0"),
                 (6, p("Highest", "最高分"), f'=IF(COUNT({marks})=0,"",MAX({marks}))', AMBER, "0.0"), (8, p("Lowest", "最低分"), f'=IF(COUNT({marks})=0,"",MIN({marks}))', CORAL, "0.0"),
                 (10, p("Passed", "及格率"), f'=IF(COUNT({marks})=0,"",COUNTIF({marks},">=60")/COUNT({marks}))', GREEN, "0%")))
    ws.freeze_panes = f"D{first}"
    s.print_setup(f"A1:O{last}", True, lang)
    book.save(OUT / f"gradebook-{lang}.xlsx")


def build(lang):
    for make in (expense_tracker, inventory, sales_dashboard, calendar, loan, habits, timesheet, gradebook):
        make(lang)
