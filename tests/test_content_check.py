"""Rendered body text, superscripts and margins with tiny synthetic PDF fixtures."""
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from docx import Document
from docx.oxml import OxmlElement
from pypdf import PdfWriter
from pypdf.generic import DecodedStreamObject, DictionaryObject, NameObject

from typst_office.content_check import check_render


def _write(path, sheets):
    writer = PdfWriter()
    font = DictionaryObject({NameObject("/Type"): NameObject("/Font"),
                             NameObject("/Subtype"): NameObject("/Type1"),
                             NameObject("/BaseFont"): NameObject("/Helvetica")})
    for content in sheets:
        page = writer.add_blank_page(595.276, 841.89)
        stream = DecodedStreamObject()
        stream.set_data("".join(f"BT /F 14 Tf {x} {y} Td ({text}) Tj ET\n"
                                for x, y, text in content).encode("ascii"))
        page[NameObject("/Contents")] = writer._add_object(stream)
        page[NameObject("/Resources")] = DictionaryObject({
            NameObject("/Font"): DictionaryObject({NameObject("/F"): font}),
        })
    writer.write(str(path))


class TestContentCheck(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.docx = Path(tmp.name) / "word.docx"
        self.pdf = self.docx.with_suffix(".pdf")
        doc = Document()
        doc.add_heading("Heading", 1)
        p = doc.add_paragraph("See ")
        link = OxmlElement("w:hyperlink")
        run = OxmlElement("w:r")
        text = OxmlElement("w:t")
        text.text = "result"
        run.append(text)
        link.append(run)
        p._p.append(link)
        p._p.append(OxmlElement("m:oMath"))
        p.add_run("tested")
        p.add_run()._r.append(OxmlElement("w:footnoteReference"))
        p.add_run(" by hand.")
        doc.save(self.docx)
        self.front = [(25, 790, "Title outside body")]
        self.body = [(120, 765, "Heading"), (120, 730, "See result x+y tested 1"),
                     (90, 700, "by hand."), (315, 30, "2")]

    def render(self):
        _write(self.pdf, [self.front, self.body])
        return check_render(self.docx, self.pdf, form_pages=1)

    def test_title_exception_inline_objects_and_line_breaks(self):
        result = self.render()
        self.assertEqual(result["errors"], [])
        self.assertEqual(result["stats"]["paragraphs"], 2)
        self.assertEqual(result["stats"]["headings"], 1)
        self.assertEqual(result["stats"]["inline_exceptions"], 2)

    def test_missing_text_and_hidden_title_number(self):
        self.body[1] = (120, 730, "See hidden x+y tested 1")
        self.front.append((315, 30, "1"))
        result = self.render()
        self.assertEqual(result["stats"]["missing"], 1)
        self.assertTrue(any("титульном листе" in s for s in result["errors"]))

    def test_margin_and_footer_checks(self):
        for x, y, word in ((30, 600, "левое"), (569, 650, "правое"),
                           (180, 810, "верхнее"), (180, 40, "нижнее")):
            with self.subTest(word=word):
                self.body.append((x, y, "X"))
                self.assertTrue(any(word in err for err in self.render()["errors"]))
                self.body.pop()
        self.body[-1] = (130, 30, "2")
        self.assertTrue(any("смещён" in err for err in self.render()["errors"]))
        self.body.pop()
        self.assertTrue(any("номера" in err for err in self.render()["errors"]))

    def test_inline_mention_is_not_a_section_heading(self):
        self.body[0] = (120, 765, "Note: Heading")
        self.assertEqual(self.render()["stats"]["missing"], 1)

    def test_missing_heading_and_invalid_form_count(self):
        self.body.pop(0)
        self.assertEqual(self.render()["stats"]["missing"], 1)
        for count in (-1, 2):
            with self.assertRaises(ValueError):
                check_render(self.docx, self.pdf, form_pages=count)
