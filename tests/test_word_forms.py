"""Small programmatic form fixtures. No proprietary artwork or real names."""
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.shared import Mm, Pt
from pypdf import PdfWriter
from pypdf.generic import DecodedStreamObject, DictionaryObject, NameObject, NumberObject

from typst_office.word_forms import append_form


def _form(path, *, full_image=False, blank=False, rotate=False):
    writer = PdfWriter()
    font = DictionaryObject({
        NameObject("/Type"): NameObject("/Font"),
        NameObject("/Subtype"): NameObject("/Type1"),
        NameObject("/BaseFont"): NameObject("/Helvetica"),
    })
    mark = DecodedStreamObject()
    mark.update({
        NameObject("/Type"): NameObject("/XObject"),
        NameObject("/Subtype"): NameObject("/Image"),
        NameObject("/ColorSpace"): NameObject("/DeviceRGB"),
        NameObject("/BitsPerComponent"): NumberObject(8),
        NameObject("/Width"): NumberObject(5),
        NameObject("/Height"): NumberObject(5),
    })
    mark.set_data(bytes([120, 45, 50] * 25))
    resources = DictionaryObject({
        NameObject("/Font"): DictionaryObject({NameObject("/F"): font}),
        NameObject("/XObject"): DictionaryObject({NameObject("/Mark"): writer._add_object(mark)}),
    })
    for name in (b"Study", b"Task"):
        page = writer.add_blank_page(595.276, 841.89)
        if rotate:
            page.rotate(90)
        page[NameObject("/Resources")] = resources
        content = DecodedStreamObject()
        image = b"595 0 0 842 0 0" if full_image else b"48 0 0 48 295 710"
        content.set_data(
            b"q " + image + b" cm /Mark Do Q\n"
            + (b"" if blank else (
                b"BT /F 14 Tf 310 675 Td (" + name + b") Tj ET\n"
                b"BT /F 12 Tf 85 580 Td (Supervisor) Tj ET\n"
                b"BT /F 12 Tf 410 578 Td (Reviewer) Tj ET\n"
                b"0.5 w 275 577 m 392 577 l S\n"
                b"BT /F 14 Tf 312 30 Td (2) Tj ET\n"
            ))
        )
        page[NameObject("/Contents")] = writer._add_object(content)
    writer.write(str(path))


class TestWordForms(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.pdf = Path(tmp.name) / "form.pdf"
        self.path = self.pdf.with_suffix(".docx")
        self.doc = Document()
        style = self.doc.styles.add_style("GOSTForm", WD_STYLE_TYPE.PARAGRAPH)
        style.font.name, style.font.size = "Times New Roman", Pt(12)
        section = self.doc.sections[0]
        section.page_width, section.page_height = Mm(210), Mm(297)
        section.left_margin, section.right_margin = Mm(30), Mm(15)
        section.top_margin = section.bottom_margin = Mm(20)

    def test_native_rows_with_signature_and_emblem(self):
        _form(self.pdf)
        for index in range(2):
            append_form(self.doc, self.pdf, index)
        self.doc.save(self.path)
        result = Document(self.path)
        self.assertEqual(len(result.inline_shapes), 2)
        self.assertAlmostEqual(result.inline_shapes[0].width.pt, 48, places=1)
        self.assertFalse(result._element.xpath("//w:txbxContent|//w:pict|//wp:anchor"))
        self.assertTrue(result._element.xpath('//w:tab[@w:leader="underscore"]'))
        rows = result.paragraphs
        self.assertEqual([p.text for p in rows[1::3]], ["Study", "Task"])
        self.assertFalse(rows[0].paragraph_format.page_break_before)
        self.assertTrue(rows[3].paragraph_format.page_break_before)
        self.assertTrue(all(p.style.name == "GOSTForm" for p in rows))
        self.assertTrue(all(p.paragraph_format.line_spacing == 1 for p in rows))
        self.assertEqual(rows[1].runs[0].font.size.pt, 14)
        self.assertEqual(rows[2].text.split(), ["Supervisor", "Reviewer"])
        self.assertNotIn("2", "".join(p.text for p in rows))

    def test_unusable_sheets_are_not_rendered_as_page_backgrounds(self):
        for option in ("blank", "full_image", "rotate"):
            with self.subTest(option=option):
                _form(self.pdf, **{option: True})
                with self.assertRaises(ValueError):
                    append_form(self.doc, self.pdf, 0)
                self.assertEqual(self.doc.paragraphs, [])
