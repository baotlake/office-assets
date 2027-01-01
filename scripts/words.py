"""Page, style and table helpers shared by the Word templates."""
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from common import CJK, INK, LATIN, LINE, MUTED, OUT


def rgb(color):
    return RGBColor.from_string(color)


def node(tag, **values):
    element = OxmlElement("w:" + tag)
    for key, value in values.items():
        element.set(qn("w:" + key), str(value))
    return element


class Doc:
    def __init__(self, lang, name, title, accent, side=2.0, top=1.7, bottom=1.5, body=10):
        self.name, self.lang, self.accent = name, lang, accent
        self.doc = doc = Document()
        page = doc.sections[0]
        page.page_width, page.page_height = (Cm(21), Cm(29.7)) if lang == "zh" else (Cm(21.59), Cm(27.94))
        page.left_margin = page.right_margin = Cm(side)
        page.top_margin, page.bottom_margin = Cm(top), Cm(bottom)
        self.page, self.width = page, page.page_width - page.left_margin - page.right_margin
        self.style("Normal", body, INK, after=3)
        self.style("Title", 27, INK, bold=True, after=0, line=1.0)
        self.style("Subtitle", 13, accent, bold=True, before=2, after=6)
        self.style("Heading 1", 11.5, accent, bold=True, before=13, after=5)
        self.style("Heading 2", 10.5, INK, bold=True, before=5, after=0)
        self.style("List Bullet", body, INK, after=2.5)
        self.style("List Number", body, INK, after=2.5)
        # The built-in Title has a rule under it
        border = doc.styles["Title"].element.pPr.find(qn("w:pBdr"))
        if border is not None:
            doc.styles["Title"].element.pPr.remove(border)
        # Word 2013 layout: tables start at the margin, whatever the padding of their cells
        settings = doc.settings.element
        compat = settings.find(qn("w:compat"))
        if compat is None:
            compat = node("compat")
            settings.insert_element_before(compat, "w:docVars", "w:rsids", "m:mathPr", "w:themeFontLang", "w:clrSchemeMapping", "w:shapeDefaults", "w:decimalSymbol", "w:listSeparator")
        compat.append(node("compatSetting", name="compatibilityMode", uri="http://schemas.microsoft.com/office/word", val=15))
        doc.core_properties.title, doc.core_properties.author, doc.core_properties.comments = title, "Ziziyi Office", ""

    def save(self):
        self.doc.save(OUT / f"{self.name}-{self.lang}.docx")

    def style(self, name, size, color, bold=False, before=0, after=0, line=1.15):
        s = self.doc.styles[name]
        s.font.name, s.font.size, s.font.bold, s.font.italic = LATIN, Pt(size), bold, False
        s.font.color.rgb = rgb(color)
        fonts = s.element.get_or_add_rPr().get_or_add_rFonts()
        for attr in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
            fonts.attrib.pop(qn("w:" + attr), None)
        fonts.set(qn("w:eastAsia"), CJK)
        f = s.paragraph_format
        f.space_before, f.space_after, f.line_spacing = Pt(before), Pt(after), line
        return s

    def text(self, value, style=None, size=None, color=None, bold=None, align=None, before=None, after=None, where=None):
        """A paragraph at the end of the document, or of `where` (a cell or a header)."""
        p = (where or self.doc).add_paragraph(style=style)
        return self.fill(p, value, size, color, bold, align, before, after)

    def fill(self, p, value, size=None, color=None, bold=None, align=None, before=None, after=None):
        run = p.add_run(value)
        if size:
            run.font.size = Pt(size)
        if color:
            run.font.color.rgb = rgb(color)
        if bold is not None:
            run.bold = bold
        if align is not None:
            p.alignment = align
        if before is not None:
            p.paragraph_format.space_before = Pt(before)
        if after is not None:
            p.paragraph_format.space_after = Pt(after)
        return p

    def rule(self, paragraph, color=LINE, side="bottom", size=8, space=4):
        borders = node("pBdr")
        borders.append(node(side, val="single", sz=size, space=space, color=color))
        paragraph._p.get_or_add_pPr().insert_element_before(borders, "w:shd", "w:tabs", "w:spacing", "w:ind", "w:jc", "w:rPr")
        return paragraph

    def heading(self, text):
        return self.rule(self.doc.add_heading(text, 1))

    def right_tab(self, p, width=None):
        p.paragraph_format.tab_stops.add_tab_stop(width or self.width, WD_TAB_ALIGNMENT.RIGHT)
        return p

    def table(self, rows, widths, where=None):
        """A borderless table; widths are in cm, None takes what is left."""
        total = self.width if where is None else where.width
        rest = total - sum(Cm(w) for w in widths if w)
        sizes = [Cm(w) if w else rest for w in widths]
        t = self.doc.add_table(rows, len(widths)) if where is None else where.add_table(rows, len(widths))
        t.alignment, t.autofit = WD_TABLE_ALIGNMENT.LEFT, False
        margins = node("tblCellMar")
        margins.extend([node("left", w=0, type="dxa"), node("right", w=0, type="dxa")])
        look = t._tbl.tblPr.find(qn("w:tblLook"))
        t._tbl.tblPr.append(margins) if look is None else look.addprevious(margins)
        for i, w in enumerate(sizes):
            t.columns[i].width = w
            for cell in t.columns[i].cells:
                cell.width = w
        return t

    def shade(self, cell, color):
        cell._tc.get_or_add_tcPr().append(node("shd", val="clear", color="auto", fill=color))

    def pad(self, cell, top=0, left=0, bottom=0, right=0):
        margins = node("tcMar")
        for side, value in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
            margins.append(node(side, w=int(value * 567), type="dxa"))
        cell._tc.get_or_add_tcPr().append(margins)

    def edge(self, cell, color=LINE, size=4, sides=("bottom",)):
        borders = node("tcBorders")
        for side in ("top", "left", "bottom", "right"):
            if side in sides:
                borders.append(node(side, val="single", sz=size, space=0, color=color))
        props = cell._tc.get_or_add_tcPr()
        after = next((c for c in props if c.tag in (qn("w:shd"), qn("w:tcMar"), qn("w:vAlign"))), None)
        props.append(borders) if after is None else after.addprevious(borders)

    def grid(self, heads, rows, widths, fill=None, size=9.5, aligns=None):
        """A table with a coloured heading row and a line under each row."""
        t = self.table(len(rows) + 1, widths)
        for r, values in enumerate([heads, *rows]):
            for c, value in enumerate(values):
                cell = t.cell(r, c)
                if r == 0:
                    self.shade(cell, fill or self.accent)
                self.edge(cell)
                self.pad(cell, .13, .2, .13, .2)
                self.fill(cell.paragraphs[0], value, size, "FFFFFF" if r == 0 else None, r == 0 or None, aligns[c] if aligns else None, after=0)
        t.rows[0]._tr.get_or_add_trPr().append(node("tblHeader"))
        for row in t.rows:
            row._tr.get_or_add_trPr().insert(0, node("cantSplit"))
        return t

    def page_number(self, left=""):
        """Footer with a text on the left and the page number on the right."""
        p = self.page.footer.paragraphs[0]
        # The Footer style has tab stops of its own
        p.style = self.doc.styles["Normal"]
        self.right_tab(p)
        self.fill(p, left + "\t", 8.5, MUTED)
        run = p.add_run()
        run.font.size, run.font.color.rgb = Pt(8.5), rgb(MUTED)
        for part in (node("fldChar", fldCharType="begin"), None, node("fldChar", fldCharType="end")):
            if part is None:
                part = node("instrText")
                part.text = "PAGE"
            run._r.append(part)
