"""Optional python-docx helpers for new, untemplated documents only."""
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align


def _font(target, size, face, bold):
    font = target.font
    font.name = 'Times New Roman'
    font.size = Pt(size)
    font.color.rgb = RGBColor(0, 0, 0)
    font.bold = bold
    fonts = target.element.get_or_add_rPr().rFonts
    for key in list(fonts.attrib):
        if 'theme' in key.lower():
            del fonts.attrib[key]
    fonts.set(qn('w:eastAsia'), face)


def new_document():
    """Create a blank A4 document with native heading and body styles."""
    doc = Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Mm(210), Mm(297)
    section.left_margin = section.right_margin = Mm(25.4)
    section.top_margin = section.bottom_margin = Mm(25.4)
    normal = doc.styles['Normal']
    _font(normal, 12, '宋体', False)
    body = normal.paragraph_format
    body.first_line_indent = Pt(24)
    body.space_before, body.space_after = Pt(0), Pt(6)
    body.line_spacing = 1.5
    body.widow_control = True
    for style in doc.styles:
        if style.name.startswith('List ') and style.type == 1:
            style.paragraph_format.first_line_indent = Pt(0)
    for level in range(10):
        style = doc.styles[f'Heading {level}' if level else 'Title']
        _font(style, 16 if not level else 14 if level == 1 else 12, '黑体', True)
        style.font.italic = False
        for item in style.element.xpath('./w:pPr/w:pBdr | ./w:rPr/w:spacing'):
            item.getparent().remove(item)
        fmt = style.paragraph_format
        fmt.alignment = Align.LEFT if level else Align.CENTER
        fmt.first_line_indent = Pt(0)
        fmt.space_before, fmt.space_after = (Pt(14), Pt(6)) if level else (Pt(0), Pt(18))
        fmt.keep_with_next = True
    return doc


def style_table(table, quantities=()):
    """Apply to a freshly filled plain table. Quantities are zero-based columns."""
    table.style = 'Normal Table'
    props = table._tbl.tblPr
    for old in props.xpath('./w:tblBorders | ./w:shd'):
        props.remove(old)
    borders = OxmlElement('w:tblBorders')
    for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        edge = OxmlElement('w:' + side)
        horizontal = side in ('top', 'bottom', 'insideH')
        edge.set(qn('w:val'), 'single' if horizontal else 'nil')
        if horizontal:
            edge.set(qn('w:sz'), '4')
            edge.set(qn('w:color'), '000000')
        borders.append(edge)
    props.insert_element_before(borders, 'w:tblLayout', 'w:tblCellMar', 'w:tblLook')
    for i, row in enumerate(table.rows):
        if i == 0:
            tr = row._tr.get_or_add_trPr()
            if not tr.xpath('./w:tblHeader'):
                tr.append(OxmlElement('w:tblHeader'))
        for j, cell in enumerate(row.cells):
            for p in cell.paragraphs:
                p.alignment = Align.CENTER if j in quantities else Align.LEFT
                fmt = p.paragraph_format
                fmt.first_line_indent = Pt(0)
                fmt.space_before = fmt.space_after = Pt(4)
                fmt.line_spacing = 1.15
                fmt.keep_with_next = i == 0
                for run in p.runs:
                    _font(run, 11, '宋体', i == 0)
