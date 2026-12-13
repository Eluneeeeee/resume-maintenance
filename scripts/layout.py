"""Render a reviewed resume brief as an editable A4 document from a blank page."""

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor


BLACK, BLUE, GRAY = "000000", "16456C", "595959"
SECTIONS = {
    "zh": ("教育背景", "项目经历", "实习经历", "专业技能"),
    "en": ("Education", "Projects", "Internship Experience", "Skills"),
}


def _text(paragraph, text, size=10.5, *, bold=False, underline=False, color=BLACK):
    run = paragraph.add_run(text)
    run.font.name = "Liberation Sans"
    # Word selects a separate typeface for East Asian glyphs.
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Noto Sans CJK SC")
    run.font.size = Pt(size)
    run.font.color.rgb = RGBColor.from_string(color)
    run.bold, run.underline = bold, underline


def _heading(doc, title):
    p = doc.add_paragraph()
    _text(p, title, 13, bold=True, color=BLUE)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = Pt(20)
    p.paragraph_format.keep_with_next = True
    borders = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    for key, value in (("val", "single"), ("sz", "5"), ("space", "1"), ("color", BLUE)):
        bottom.set(qn("w:" + key), value)
    borders.append(bottom)
    p._p.get_or_add_pPr().insert_element_before(borders, "w:spacing")


def _rows(doc, count, widths, *, dated=False):
    """Use fixed widths in mm so Word and LibreOffice share the same columns."""
    table = doc.add_table(rows=count, cols=len(widths))
    table.autofit = False
    margins = OxmlElement("w:tblCellMar")
    for side in ("top", "left", "bottom", "right"):
        edge = OxmlElement("w:" + side)
        edge.set(qn("w:w"), "0")
        edge.set(qn("w:type"), "dxa")
        margins.append(edge)
    table._tbl.tblPr.insert_element_before(margins, "w:tblLook")
    for column, width in zip(table.columns, widths):
        column.width = Mm(width)
        for cell in column.cells:
            cell.width = Mm(width)
    for row in table.rows:
        paragraphs = [cell.paragraphs[0] for cell in row.cells]
        if dated:
            paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.RIGHT
        for p in paragraphs:
            p.paragraph_format.space_before = Pt(2)
        yield paragraphs


def render(data, path):
    """Write a DOCX using only the supplied display fields and built-in styles."""
    lang = data.get("language", "zh")
    education, projects, internship, skills = data.get("sections", SECTIONS[lang])
    gap = "　" if lang == "zh" else "   "
    doc = Document()
    # Discard metadata supplied by the library's default package.
    doc.core_properties._element.clear()
    section = doc.sections[0]
    section.page_width, section.page_height = Mm(210), Mm(297)
    section.left_margin = section.right_margin = Mm(16)
    section.top_margin = section.bottom_margin = Mm(13)
    normal = doc.styles["Normal"].paragraph_format
    normal.space_before = normal.space_after = Pt(0)
    normal.line_spacing = Pt(16)

    for key, size in (("name", 22), ("headline", 10.5), ("contact", 10.5)):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.line_spacing = Pt(33 if key == "name" else 17)
        _text(p, data[key], size, bold=key == "name")

    _heading(doc, education)
    widths = (61, 66, 51) if lang == "zh" else (64, 62, 52)
    rows = _rows(doc, len(data["education"]), widths, dated=True)
    for (school, degree, date), (left, middle, right) in zip(data["education"], rows):
        _text(left, school, bold=True)
        _text(middle, degree, 10)
        _text(right, date, 9.5, color=GRAY)
    summary = doc.add_paragraph()
    summary.paragraph_format.space_before = Pt(3)
    _text(summary, data["summary"], 10, color=GRAY)

    def experience(entry):
        title, role, date, bullets = entry
        left, right = next(_rows(doc, 1, (130, 48), dated=True))
        left.paragraph_format.space_before = Pt(5)
        right.paragraph_format.space_before = Pt(5)
        _text(left, title, 11, bold=True, underline=True)
        _text(left, gap + role, 10, color=GRAY)
        _text(right, date, 9.5, color=GRAY)
        for label, action in bullets:
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Pt(13)
            p.paragraph_format.first_line_indent = Pt(-13)
            p.paragraph_format.tab_stops.add_tab_stop(Pt(13))
            p.paragraph_format.space_before = Pt(2)
            _text(p, "•\t" + label + gap + action)

    _heading(doc, projects)
    for entry in data["projects"]:
        experience(entry)
    if data.get("internship"):
        _heading(doc, internship)
        experience(data["internship"])

    _heading(doc, skills)
    widths = (24, 154) if lang == "zh" else (36, 142)
    rows = _rows(doc, len(data["skills"]), widths)
    for (label, body), (left, right) in zip(data["skills"], rows):
        _text(left, label, bold=True)
        _text(right, body)
    doc.save(path)
