"""Word styles for the A4 study profile, independent of fixed PDF line positions."""
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor


def element(tag, **attrs):
    node = OxmlElement("w:" + tag)
    for k, v in attrs.items():
        node.set(qn("w:" + k), str(v))
    return node


def field(par, code, cached="1"):
    for kind in ("begin", "separate", "end"):
        par.add_run()._r.append(element("fldChar", fldCharType=kind))
        if kind == "begin":
            inst = element("instrText")
            inst.set(qn("xml:space"), "preserve")
            inst.text = " " + code + " "
            par.add_run()._r.append(inst)
        if kind == "separate":
            par.add_run(cached)


# Profile measurements for Times New Roman 14 pt in Writer/Word. Paragraphs
# still use relative line spacing. These distances only separate unlike blocks.
SINGLE = 16.1
BODY_STEP = SINGLE * 1.5
CAPTION_GAP = BODY_STEP - SINGLE
TABLE_GAP = BODY_STEP - 12.7  # body baseline below a bare table edge in Writer


def create(title_page, *, language=""):
    doc = Document()
    sec = doc.sections[0]
    # ГОСТ 7.32-2017 §6.1.1. 14 pt and justification are the chosen report profile.
    sec.page_width, sec.page_height = Mm(210), Mm(297)
    sec.left_margin, sec.right_margin = Mm(30), Mm(15)
    sec.top_margin, sec.bottom_margin = Mm(20), Mm(20)
    sec.header_distance = sec.footer_distance = Mm(8)
    sec.different_first_page_header_footer = title_page

    def style(name, *, size=14, weight=False, align=Align.LEFT, indent=0,
              spacing=1.5, heading=False, new=False, face="Times New Roman"):
        styles = doc.styles
        s = styles[name] if name in styles else styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        if name != "Normal":
            s.base_style = styles["Normal"]
        props = s.element.get_or_add_rPr()
        for child in list(props):
            props.remove(child)
        s.font.name, s.font.size = face, Pt(size)
        # Theme fonts in the stock Heading styles otherwise override the explicit face.
        for key in ("cs", "eastAsia"):
            props.rFonts.set(qn("w:" + key), face)
        if weight:
            s.font.bold = True
        s.font.color.rgb = RGBColor(0, 0, 0)
        if language:
            props.append(element("lang", val=language))
        fmt = s.paragraph_format
        fmt.alignment = align
        fmt.first_line_indent = Mm(indent)
        fmt.left_indent = fmt.right_indent = Pt(0)
        # 1.5 lines are w:lineRule=auto, w:line=360. A fixed number of pt is a different rule.
        fmt.line_spacing = spacing
        fmt.space_before = Pt(0)
        fmt.space_after = Pt(0)
        fmt.keep_together = fmt.keep_with_next = heading
        if heading:
            s.element.get_or_add_pPr().insert_element_before(
                element("suppressAutoHyphens"), "w:spacing", "w:ind", "w:jc")
        fmt.page_break_before = new
        fmt.widow_control = True
        s.next_paragraph_style = styles["Normal"]
        return s

    style("Normal", align=Align.JUSTIFY, indent=12.5)
    # §§6.2–6.4. The number of components alone does not determine the paragraph role.
    for i in range(1, 5):
        style(f"Heading {i}", weight=i <= 2, heading=True, new=i == 1, indent=12.5)
    style("GOSTSection", align=Align.CENTER, weight=True, heading=True, new=True)
    style("GOSTFooter", align=Align.CENTER, spacing=1.)
    style("GOSTFigure", align=Align.CENTER, spacing=1.)
    # §6.8.1. The empty line on either side belongs to the displayed equation.
    equation = style("GOSTEquation").paragraph_format
    equation.space_before = equation.space_after = Pt(BODY_STEP)
    equation.keep_together = True
    style("GOSTList", indent=12.5)
    style("GOSTNote", indent=12.5, size=12, align=Align.JUSTIFY)
    # §§6.5.8, 6.6.3. Single spacing inside captions, no syllable breaks.
    caption = style("GOSTCaption", spacing=1.)
    caption.paragraph_format.keep_together = True
    caption.element.get_or_add_pPr().insert_element_before(
        element("suppressAutoHyphens"), "w:spacing", "w:ind", "w:jc")
    style("GOSTForm", size=12, spacing=1.)
    style("GOSTCell", size=12, spacing=1.5)
    style("GOSTFootnote", size=12, spacing=1.)
    style("GOSTTerm")
    style("GOSTCode", size=12, face="Courier New", spacing=1.)
    style("GOSTOutline")
    style("GOSTReference", indent=12.5)
    footer = sec.footer.paragraphs[0]
    footer.style = "GOSTFooter"
    field(footer, "PAGE")
    if title_page:
        sec.first_page_footer.paragraphs[0].style = "GOSTFooter"
    return doc
