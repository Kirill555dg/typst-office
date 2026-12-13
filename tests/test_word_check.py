"""These tests inspect WordprocessingML, independently of the exporter and PDF renderer."""
from pathlib import Path
import tempfile
import unittest

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor
from PIL import Image

from typst_office.word_check import check_docx


def fixture():
    doc = Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Mm(210), Mm(297)
    section.left_margin, section.right_margin = Mm(30), Mm(15)
    section.top_margin = section.bottom_margin = Mm(20)
    section.different_first_page_header_footer = True
    normal = doc.styles["Normal"]
    normal.font.name, normal.font.size = "Times New Roman", Pt(14)
    normal.font.color.rgb = RGBColor(0, 0, 0)
    pf = normal.paragraph_format
    pf.first_line_indent, pf.line_spacing = Mm(12.5), 1.5
    pf.space_before = pf.space_after = Pt(0)
    pf.alignment = Align.JUSTIFY

    footer = section.footer.paragraphs[0]
    footer.alignment = Align.CENTER
    footer.paragraph_format.first_line_indent = Mm(0)
    field = OxmlElement("w:fldSimple")
    field.set(qn("w:instr"), " PAGE ")
    footer._p.append(field)
    for name in ("GOSTForm", "GOSTSection", "GOSTCell", "Body"):
        doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH).base_style = normal
    doc.add_paragraph("Образец", "GOSTForm")
    title = doc.styles["GOSTSection"]
    title.paragraph_format.alignment = Align.CENTER
    title.paragraph_format.page_break_before = True
    title.paragraph_format.first_line_indent = Mm(0)
    title.font.bold = True
    doc.add_paragraph("ВВЕДЕНИЕ", title)
    for i in range(1, 5):
        h = doc.styles[f"Heading {i}"]
        h.font.name, h.font.size = normal.font.name, Pt(14)
        for slot in ("asciiTheme", "hAnsiTheme"):
            h.element.rPr.rFonts.attrib.pop(qn("w:" + slot), None)
        h.font.color.rgb = RGBColor(0, 0, 0)
        h.font.bold = i <= 2
        h.paragraph_format.alignment = Align.LEFT
        h.paragraph_format.page_break_before = i == 1
        doc.add_heading(f"Заголовок {i}", i)
    doc.add_paragraph("Обычный текст.", "Body")
    return doc


class TestWordCheck(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.dest = Path(tmp.name) / "sample.docx"
        self.doc = fixture()

    def audit(self, **options):
        self.doc.save(self.dest)
        return check_docx(self.dest, **options)

    def test_theme_can_override_named_font(self):
        heading = self.doc.styles["Heading 2"]
        heading.element.rPr.rFonts.set(qn("w:asciiTheme"), "majorHAnsi")
        self.assertTrue(any("Times New Roman" in x for x in self.audit()["errors"]))

    def test_inheritance_and_heading_roles(self):
        report = self.audit()
        self.assertEqual(report["errors"], [])
        self.assertEqual(report["stats"]["body"], 1)
        self.assertEqual(report["stats"]["headings"], 5)
        self.assertIn("GOSTForm", report["warnings"][0])

    def test_direct_and_character_style_overrides(self):
        frame = self.doc.paragraphs[-1]
        run = frame.add_run("Часть")
        run.font.size = Pt(11)
        run.font.color.rgb = RGBColor(255, 0, 0)
        s = self.doc.styles.add_style("WrongFont", WD_STYLE_TYPE.CHARACTER)
        s.font.name = "Arial"
        frame.add_run("Другая часть", s)
        errors = " ".join(self.audit()["errors"])
        for text in ("Абзац 7", "Фрагмент 2", "14 пт", "чёрным", "Фрагмент 3", "Times New Roman"):
            self.assertIn(text, errors)

    def test_paragraph_and_style_changes(self):
        self.doc.paragraphs[1].alignment = Align.RIGHT
        self.doc.paragraphs[2].paragraph_format.page_break_before = False
        self.doc.styles["Heading 2"].font.bold = False
        self.doc.styles["Heading 4"].font.bold = True
        p = self.doc.paragraphs[-1].paragraph_format
        p.first_line_indent = Pt(0)
        p.line_spacing = Pt(21)
        p.space_after = Pt(1)
        p.alignment = Align.LEFT
        errors = " ".join(self.audit()["errors"])
        for text in ("по центру", "новой страницы", "полужирное", "обычное начертание",
                     "12,5 мм", "межстрочный", "нулевыми", "по ширине"):
            self.assertIn(text, errors)

    def test_footer_and_later_sections(self):
        s = self.doc.add_section()
        s.different_first_page_header_footer = False
        self.assertEqual(self.audit()["errors"], [])
        s.left_margin = Mm(27)
        s.page_height = Mm(250)
        p = self.doc.sections[0].footer.paragraphs[0]
        p.alignment = Align.LEFT
        errors = " ".join(self.audit()["errors"])
        for text in ("Раздел 2", "30 мм", "A4", "по центру"):
            self.assertIn(text, errors)
        p._p.find(qn("w:fldSimple")).set(qn("w:instr"), " NUMPAGES ")
        self.assertIn("поле PAGE", " ".join(self.audit()["errors"]))

    def test_complex_field_without_title_page(self):
        s = self.doc.sections[0]
        s.different_first_page_header_footer = False
        p = s.footer.paragraphs[0]
        p.clear()
        for kind in ("begin", "instr", "end"):
            r = p.add_run()
            if kind == "instr":
                item = OxmlElement("w:instrText")
                item.text = " PAGE "
            else:
                item = OxmlElement("w:fldChar")
                item.set(qn("w:fldCharType"), kind)
            r._r.append(item)
        self.assertIn("титульном", " ".join(self.audit()["errors"]))
        self.assertEqual(self.audit(title_page=False)["errors"], [])

    def test_boxes_and_picture_only_are_not_native_text(self):
        self.doc.paragraphs[-1].clear().add_run()._r.append(OxmlElement("w:txbxContent"))
        errors = " ".join(self.audit()["errors"])
        self.assertIn("рамки", errors)
        self.assertIn("редактируемых", errors)
        self.doc = Document()
        image = self.dest.with_suffix(".png")
        Image.new("RGB", (20, 20)).save(image)
        self.doc.add_picture(str(image))
        self.assertIn("редактируемых", " ".join(self.audit()["errors"]))
