"""Slide layouts shared by the decks in decks.py. Colours and fonts come from the theme."""
from lxml import etree
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION, XL_MARKER_STYLE, XL_TICK_LABEL_POSITION, XL_TICK_MARK
from pptx.enum.dml import MSO_THEME_COLOR as T
from pptx.enum.shapes import MSO_SHAPE as M
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from common import OUT
from deck import new_presentation

WHITE, INK, DEEP, SOFT = T.BACKGROUND_1, T.TEXT_1, T.TEXT_2, T.BACKGROUND_2
A1, A2, A3, A4, GREY, LINE = T.ACCENT_1, T.ACCENT_2, T.ACCENT_3, T.ACCENT_4, T.ACCENT_5, T.ACCENT_6
MIDDLE, CENTER, RIGHT, LEFT = MSO_ANCHOR.MIDDLE, PP_ALIGN.CENTER, PP_ALIGN.RIGHT, PP_ALIGN.LEFT


class Deck:
    """decor: bar, rule, band or side. card: top, left, solid or round."""

    def __init__(self, lang, name, title, theme, decor="bar", card="top", bg=WHITE, ink=INK, head=DEEP, surface=SOFT, colors=(A1, A2, A3, A4)):
        self.lang, self.name, self.decor, self.card = lang, name, decor, card
        self.bg, self.ink, self.deep, self.surface, self.colors = bg, ink, head, surface, colors
        self.prs, self.layout = new_presentation(lang, theme)
        self.prs.core_properties.title, self.prs.core_properties.author = title, "Ziziyi Office"

    def save(self):
        self.prs.save(OUT / f"{self.name}-{self.lang}.pptx")

    # Pieces

    def slide(self, title, box=(.8, .6, 11.7, .9), size=28, color=None, bg=None, align=LEFT):
        s = self.prs.slides.add_slide(self.layout)
        s.background.fill.solid()
        s.background.fill.fore_color.theme_color = bg or self.bg
        h = s.shapes.title
        h.left, h.top, h.width, h.height = (Inches(v) for v in box)
        frame = h.text_frame
        frame.word_wrap, frame.vertical_anchor = True, MIDDLE
        frame.margin_left = frame.margin_right = 0
        frame.text = title
        for para in frame.paragraphs:
            para.alignment = align
            para.font.size, para.font.bold, para.font.color.theme_color = Pt(size), True, color or self.deep
        return s

    def shape(self, s, x, y, w, h, color, kind=M.RECTANGLE, alpha=None, line=None):
        r = s.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
        r._element.remove(r._element.find(qn("p:style")))
        if color is None:
            r.fill.background()
        else:
            r.fill.solid()
            r.fill.fore_color.theme_color = color
            if alpha is not None:
                node = r._element.spPr.find(qn("a:solidFill"))[0]
                etree.SubElement(node, qn("a:alpha")).set("val", str(alpha * 1000))
        if line:
            r.line.color.theme_color, r.line.width = line[0], Pt(line[1])
        else:
            r.line.fill.background()
        if kind == M.ROUNDED_RECTANGLE:
            r.adjustments[0] = min(.5, .12 / min(w, h))
        return r

    def text(self, s, x, y, w, h, value, size=15, color=None, bold=False, align=LEFT, anchor=MSO_ANCHOR.TOP, bullets=False):
        frame = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)).text_frame
        frame.word_wrap, frame.vertical_anchor = True, anchor
        frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
        for i, line in enumerate(value if isinstance(value, (list, tuple)) else [value]):
            para = frame.paragraphs[0] if i == 0 else frame.add_paragraph()
            run = para.add_run()
            run.text, para.alignment, para.line_spacing = line, align, 1.1
            run.font.size, run.font.bold, run.font.color.theme_color = Pt(size), bold, color or self.ink
            if bullets:
                para.space_after = Pt(9)
                props = para._p.get_or_add_pPr()
                props.set("marL", "228600")
                props.set("indent", "-228600")
                etree.SubElement(props, qn("a:buFont")).set("typeface", "Arial")
                etree.SubElement(props, qn("a:buChar")).set("char", "•")
        return frame

    def page(self, title):
        """A content slide with the deck's title decoration and page number."""
        d = self.decor
        if d == "band":
            s = self.slide(title, (.8, .25, 11.7, .9), color=WHITE)
            band = self.shape(s, 0, 0, 13.333, 1.4, self.deep)
            accent = self.shape(s, 0, 1.4, 13.333, .07, A1)
            for shape in (accent, band):
                s.shapes._spTree.remove(shape._element)
                s.shapes._spTree.insert(2, shape._element)
        elif d == "side":
            s = self.slide(title, (1.0, .6, 11.5, .9))
            self.shape(s, 0, 0, .35, 7.5, self.deep)
            self.shape(s, 0, .6, .35, .9, A1)
        else:
            s = self.slide(title)
            if d == "bar":
                self.shape(s, .8, .5, .7, .08, A1)
            else:
                self.shape(s, .8, 1.55, 11.7, .02, LINE)
                self.shape(s, .8, 1.535, 1.5, .05, A1)
        self.text(s, 12.0, 6.95, .55, .3, str(len(self.prs.slides)), 10, GREY, align=RIGHT)
        return s

    def box(self, s, x, y, w, h, color):
        """The deck's card. Returns the colours for text on it."""
        if self.card == "solid":
            self.shape(s, x, y, w, h, color)
            return WHITE, WHITE
        self.shape(s, x, y, w, h, self.surface, M.ROUNDED_RECTANGLE if self.card == "round" else M.RECTANGLE)
        if self.card == "top":
            self.shape(s, x, y, w, .08, color)
        elif self.card == "left":
            self.shape(s, x, y, .08, h, color)
        return self.deep, self.ink

    def columns(self, n, gap=.3):
        w = (11.7 - gap * (n - 1)) / n
        return [(.8 + i * (w + gap), w, self.colors[i % len(self.colors)]) for i in range(n)]

    def circle(self, s, x, y, size, color, label, points=18):
        frame = self.shape(s, x, y, size, size, color, M.OVAL).text_frame
        frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
        frame.vertical_anchor, frame.text = MIDDLE, label
        para = frame.paragraphs[0]
        para.alignment, para.font.size, para.font.bold, para.font.color.theme_color = CENTER, Pt(points), True, WHITE

    # Layouts

    def agenda(self, title, items):
        s = self.slide(title, (.8, 2.9, 3.2, 1.5), 34, WHITE)
        panel = self.shape(s, 0, 0, 4.6, 7.5, self.deep if self.bg != self.deep else A1)
        s.shapes._spTree.remove(panel._element)
        s.shapes._spTree.insert(2, panel._element)
        self.shape(s, .8, 2.7, .7, .08, WHITE if self.bg == self.deep else A1)
        step = 5.7 / len(items)
        for i, item in enumerate(items):
            y = .9 + i * step
            self.text(s, 5.5, y, .9, step, f"{i + 1:02}", 26, A1, True, anchor=MIDDLE)
            self.text(s, 6.5, y, 6.0, step, item, 20, self.deep, anchor=MIDDLE)
            if i:
                self.shape(s, 5.5, y, 7.0, .012, LINE)

    def section(self, no, title, sub):
        s = self.slide(title, (3.6, 2.6, 8.9, 1.2), 40, WHITE, A1)
        self.text(s, .8, 2.3, 2.6, 2.2, no, 96, WHITE, True, anchor=MIDDLE)
        self.text(s, 3.6, 3.9, 8.5, .9, sub, 18, WHITE)

    def stats(self, title, items, note=None):
        s = self.page(title)
        for (x, w, color), (label, big, more) in zip(self.columns(len(items)), items):
            strong, ink = self.box(s, x, 2.1, w, 3.7, color)
            self.text(s, x + .35, 2.5, w - .5, .4, label, 15, ink)
            self.text(s, x + .35, 3.05, w - .5, .9, big, 38 if len(items) < 4 else 34, color if strong != WHITE else WHITE, True)
            self.text(s, x + .35, 4.25, w - .6, 1.3, more, 14, ink)
        if note:
            self.text(s, .8, 6.25, 10.5, .4, note, 11, GREY)

    def cards(self, title, items, numbered=True):
        s = self.page(title)
        for i, ((x, w, color), (head, body)) in enumerate(zip(self.columns(len(items)), items)):
            strong, ink = self.box(s, x, 2.1, w, 3.8, color)
            y = 2.55
            if numbered:
                if strong == WHITE:
                    self.text(s, x + .35, y, 1.5, .7, f"{i + 1:02}", 30, WHITE, True)
                else:
                    self.circle(s, x + .35, y, .65, color, str(i + 1))
                y += 1.0
            self.text(s, x + .35, y, w - .6, .5, head, 20, strong, True)
            self.text(s, x + .35, y + .65, w - .65, 5.8 - y - .65, body, 16, ink)

    def _axes(self, chart, legend, fmt, labels):
        chart.has_title = False
        chart.font.size, chart.font.color.theme_color = Pt(12), self.ink
        chart.has_legend = legend
        if legend:
            chart.legend.position, chart.legend.include_in_layout = XL_LEGEND_POSITION.TOP, False
        chart.value_axis.visible, chart.value_axis.has_major_gridlines = not labels, not labels
        if not labels:
            chart.value_axis.major_gridlines.format.line.color.theme_color = LINE
            chart.value_axis.format.line.fill.background()
            chart.value_axis.tick_labels.number_format, chart.value_axis.tick_labels.number_format_is_linked = fmt, False
        else:
            chart.value_axis.tick_label_position = XL_TICK_LABEL_POSITION.NONE
            chart.value_axis.major_tick_mark = XL_TICK_MARK.NONE
            chart.value_axis.format.line.fill.background()
        chart.category_axis.format.line.color.theme_color = LINE
        # Programs paint the plot white unless told not to
        area = chart._chartSpace.chart.plotArea
        shape = etree.SubElement(area, qn("c:spPr"))
        etree.SubElement(shape, qn("a:noFill"))

    def chart(self, title, cats, series, unit, facts=(), kind="column", fmt="#,##0"):
        s = self.page(title)
        data = CategoryChartData()
        data.categories = cats
        for name, values in series:
            data.add_series(name, values)
        kinds = {"column": XL_CHART_TYPE.COLUMN_CLUSTERED, "bar": XL_CHART_TYPE.BAR_CLUSTERED, "line": XL_CHART_TYPE.LINE_MARKERS, "stack": XL_CHART_TYPE.COLUMN_STACKED}
        wide = 7.7 if facts else 11.9
        self.text(s, .8, 1.8, 7, .35, unit, 13, GREY)
        chart = s.shapes.add_chart(kinds[kind], Inches(.7), Inches(2.15), Inches(wide), Inches(4.5), data).chart
        labels = kind in ("column", "bar")
        self._axes(chart, len(series) > 1, fmt, labels)
        plot = chart.plots[0]
        if labels:
            plot.gap_width, plot.has_data_labels = 55, True
            plot.data_labels.number_format, plot.data_labels.number_format_is_linked = fmt, False
            plot.data_labels.position, plot.data_labels.font.size, plot.data_labels.font.bold = XL_LABEL_POSITION.OUTSIDE_END, Pt(12), True
            plot.data_labels.font.color.theme_color = self.ink
        if kind == "bar":
            chart.category_axis.reverse_order = True
        if kind == "column" and len(series) > 1:
            plot.overlap = -5
        if kind == "stack":
            plot.gap_width, plot.overlap = 60, 100
        for one, color in zip(plot.series, self.colors):
            if kind == "line":
                one.smooth = False
                one.format.line.color.theme_color, one.format.line.width = color, Pt(3)
                one.marker.style, one.marker.size = XL_MARKER_STYLE.CIRCLE, 8
                one.marker.format.fill.solid()
                one.marker.format.fill.fore_color.theme_color = color
                one.marker.format.line.color.theme_color = color
            else:
                one.format.fill.solid()
                one.format.fill.fore_color.theme_color = color
        for i, (big, label) in enumerate(facts):
            y = 2.2 + i * 1.5
            self.shape(s, 8.9, y, .06, 1.1, self.colors[i % len(self.colors)])
            self.text(s, 9.2, y, 3.4, .6, big, 28, self.deep, True)
            self.text(s, 9.2, y + .62, 3.3, .6, label, 14, GREY)

    def donut(self, title, parts, center):
        s = self.page(title)
        data = CategoryChartData()
        data.categories = [label for label, _, _ in parts]
        data.add_series(title, [share for _, share, _ in parts])
        chart = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, Inches(.6), Inches(1.9), Inches(4.9), Inches(4.9), data).chart
        chart.has_title = chart.has_legend = False
        chart.plots[0]._element.find(qn("c:holeSize")).set("val", "62")
        shades = (*self.colors, GREY, LINE)
        for i in range(len(parts)):
            point = chart.plots[0].series[0].points[i].format
            point.fill.solid()
            point.fill.fore_color.theme_color = shades[i]
            point.line.color.theme_color = self.bg
        self.text(s, 1.95, 3.75, 2.2, .7, center[0], 26, self.deep, True, CENTER, MIDDLE)
        self.text(s, 1.95, 4.4, 2.2, .4, center[1], 13, GREY, align=CENTER)
        step = 4.6 / len(parts)
        for i, (label, share, body) in enumerate(parts):
            y = 2.05 + i * step
            self.shape(s, 6.3, y + .12, .28, .28, shades[i])
            self.text(s, 6.85, y, 4.2, .45, label, 18, self.deep, True)
            self.text(s, 6.85, y + .42, 4.4, .6, body, 13)
            self.text(s, 11.2, y, 1.3, .5, f"{share}%", 24, self.deep, True, RIGHT)

    def table(self, title, heads, rows, first=3.6, highlight=None):
        s = self.page(title)
        n, height = len(heads), min(.72, 4.6 / (len(rows) + 1))
        grid = s.shapes.add_table(len(rows) + 1, n, Inches(.8), Inches(2.0), Inches(11.7), Inches(height * (len(rows) + 1))).table
        for c in range(n):
            grid.columns[c].width = Inches(first if c == 0 else (11.7 - first) / (n - 1))
        for r, values in enumerate([heads, *rows]):
            for c, value in enumerate(values):
                cell = grid.cell(r, c)
                cell.text, cell.vertical_anchor, cell.margin_left = value, MIDDLE, Inches(.2)
                cell.fill.solid()
                cell.fill.fore_color.theme_color = A1 if r == 0 else self.surface if r % 2 == 0 or c == highlight else self.bg
                para = cell.text_frame.paragraphs[0]
                para.alignment = LEFT if c == 0 else CENTER
                para.font.size, para.font.bold = Pt(15), r == 0 or c in (0, highlight)
                para.font.color.theme_color = WHITE if r == 0 else self.deep if c in (0, highlight) else self.ink

    def timeline(self, title, items):
        s = self.page(title)
        self.shape(s, .8, 3.33, 11.7, .04, LINE)
        for (x, w, color), (when, head, body) in zip(self.columns(len(items)), items):
            self.text(s, x, 2.5, w, .4, when, 15, GREY, True)
            self.shape(s, x, 3.2, .3, .3, color, M.OVAL)
            self.text(s, x, 3.85, w, .5, head, 20, self.deep, True)
            self.text(s, x, 4.45, w - .15, 1.6, body, 15)

    def steps(self, title, items):
        s = self.page(title)
        for i, ((x, w, color), (head, body)) in enumerate(zip(self.columns(len(items), 0), items)):
            arrow = self.shape(s, x, 2.3, w + .12 if i < len(items) - 1 else w, 1.15, color, M.PENTAGON if i == 0 else M.CHEVRON)
            arrow.adjustments[0] = .28
            self.text(s, x + (.3 if i == 0 else .45), 2.3, w - .7, 1.15, head, 18, WHITE, True, anchor=MIDDLE)
            self.text(s, x + .1, 3.85, w - .45, 2.3, body, 15, bullets=isinstance(body, list))

    def funnel(self, title, items):
        s = self.page(title)
        h = 4.5 / len(items)
        for i, ((label, value, body), color) in enumerate(zip(items, (*self.colors, GREY))):
            w = 6.4 - i * 1.05
            y = 2.05 + i * h
            self.shape(s, 4.0 - w / 2, y, w, h - .1, color)
            self.text(s, 4.0 - w / 2, y, w, h - .1, value, 20, WHITE, True, CENTER, MIDDLE)
            self.shape(s, 4.0 + w / 2 + .1, y + h / 2 - .05, 7.7 - 4.0 - w / 2, .012, LINE)
            self.text(s, 8.0, y + .02, 4.5, .4, label, 17, self.deep, True)
            self.text(s, 8.0, y + .42, 4.5, .5, body, 13)

    def quad(self, title, items):
        s = self.page(title)
        for i, ((head, points), color) in enumerate(zip(items, self.colors)):
            x, y = .8 + i % 2 * 6.0, 1.9 + i // 2 * 2.5
            self.shape(s, x, y, 5.7, 2.3, self.surface)
            self.shape(s, x, y, .1, 2.3, color)
            self.text(s, x + .4, y + .2, 5.0, .4, head, 18, color if self.bg == WHITE else self.deep, True)
            self.text(s, x + .4, y + .75, 5.0, 1.5, points, 15, bullets=len(points) > 1)

    def quote(self, text, who):
        s = self.slide(text, (1.6, 2.2, 10.1, 2.4), 32, WHITE, self.deep if self.bg != self.deep else A1)
        self.text(s, 1.5, .9, 2, 1.5, "“", 110, A1 if self.bg != self.deep else WHITE, True)
        self.text(s, 1.6, 4.9, 10, .5, who, 16, LINE if self.bg != self.deep else WHITE)

    def progress(self, title, items):
        s = self.page(title)
        step = 4.6 / len(items)
        for i, (label, done, note) in enumerate(items):
            y, color = 2.05 + i * step, self.colors[i % len(self.colors)]
            self.text(s, .8, y, 3.5, .4, label, 17, self.deep, True)
            self.text(s, .8, y + .4, 3.5, .4, note, 12, GREY)
            self.shape(s, 4.5, y + .13, 6.9, .26, self.surface)
            self.shape(s, 4.5, y + .13, max(.05, 6.9 * done / 100), .26, color)
            self.text(s, 11.5, y, 1.0, .5, f"{done}%", 20, self.deep, True, RIGHT, MIDDLE)

    def pair(self, title, left, right):
        s = self.page(title)
        for i, ((head, points), color) in enumerate(zip((left, right), self.colors)):
            x = .8 + i * 6.0
            strong, ink = self.box(s, x, 2.0, 5.7, 4.3, color)
            self.text(s, x + .45, 2.4, 4.9, .5, head, 21, strong, True)
            self.text(s, x + .45, 3.2, 4.85, 3.0, points, 18, ink, bullets=True)

    def gantt(self, title, cols, rows):
        s = self.page(title)
        left, top = 4.1, 1.95
        w, h = 8.4 / len(cols), 4.2 / len(rows)
        for i, label in enumerate(cols):
            self.text(s, left + i * w, top, w, .4, label, 13, GREY, True, CENTER, MIDDLE)
            self.shape(s, left + i * w, top + .45, .01, 4.2, LINE)
        for i, (label, start, length, note) in enumerate(rows):
            y = top + .45 + i * h
            self.shape(s, .8, y, 11.7, .01, LINE)
            self.text(s, .8, y, 3.2, h, label, 15, self.deep, True, anchor=MIDDLE)
            self.shape(s, left + start * w + .04, y + h * .2, length * w - .08, h * .6, self.colors[i % len(self.colors)], M.ROUNDED_RECTANGLE)
            self.text(s, left + start * w + .2, y, length * w - .3, h, note, 12, WHITE, True, anchor=MIDDLE)

    def team(self, title, people):
        s = self.page(title)
        for (x, w, color), (name, role, body) in zip(self.columns(len(people)), people):
            self.shape(s, x, 2.0, w, 4.3, self.surface, M.ROUNDED_RECTANGLE if self.card == "round" else M.RECTANGLE)
            self.circle(s, x + .35, 2.4, 1.1, color, name[:1], 30)
            self.text(s, x + .35, 3.8, w - .5, .4, name, 18, self.deep, True)
            self.text(s, x + .35, 4.25, w - .5, .4, role, 13, color if self.bg == WHITE else GREY, True)
            self.text(s, x + .35, 4.75, w - .6, 1.4, body, 13)
