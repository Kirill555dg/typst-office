"""Only the form prefix may be preserved as full-page pictures."""
from contextlib import closing
from io import BytesIO
from pathlib import Path
import shutil
import subprocess
from tempfile import TemporaryDirectory
import unittest
from zipfile import ZipFile

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Mm, Pt
from PIL import Image, ImageChops
from pypdf import PdfWriter
from pypdf.generic import DecodedStreamObject, NameObject
import pypdfium2 as pdfium

from typst_office.word_forms import append_fixed_forms, finish_forms, suggest_fixed
from typst_office.word_layout import create


def _sheets(path):
    # A thin rule and a coloured rectangle, deliberately no text or fonts.
    writer = PdfWriter()
    for x in (100, 150):
        page = writer.add_blank_page(595.276, 841.89)
        stream = DecodedStreamObject()
        stream.set_data(f"0.3 w 40 170 m 300 170 l S 0 0 1 rg {x} 700 40 20 re f".encode())
        page[NameObject("/Contents")] = writer._add_object(stream)
    writer.write(str(path))


class FixedForms(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.source = self.root / "forms.pdf"
        _sheets(self.source)

    def test_graphic_prefix_keeps_original_sheets_and_native_body(self):
        doc = create(True)
        append_fixed_forms(doc, self.source, 2)
        doc.add_heading("Body", level=1)
        doc.add_paragraph("Editable paragraph.")
        name = self.root / "report.docx"
        doc.save(name)
        result = Document(name)
        self.assertEqual(len(result.paragraphs), 4)
        self.assertEqual(result.paragraphs[-1].text, "Editable paragraph.")
        first, body = result.sections
        self.assertEqual([first.left_margin, first.right_margin,
                          first.top_margin, first.bottom_margin], [0] * 4)
        self.assertAlmostEqual(body.left_margin.mm, 30, places=1)
        self.assertAlmostEqual(body.right_margin.mm, 15, places=1)
        self.assertFalse(first._sectPr.xpath("w:footerReference"))
        self.assertFalse(body.footer.is_linked_to_previous)
        self.assertFalse(body.different_first_page_header_footer)
        self.assertFalse(result._element.xpath("//w:pgNumType/@w:start"))
        self.assertEqual(body.footer._element.xpath(".//w:instrText/text()"), [" PAGE "])
        self.assertFalse(result._element.xpath("//wp:inline|//w:pict|//w:txbxContent"))
        with ZipFile(name) as archive, pdfium.PdfDocument(self.source) as original:
            for i, p in enumerate(result.paragraphs[:2]):
                self.assertEqual(p.style.name, "GOSTForm")
                self.assertEqual(p.paragraph_format.page_break_before, bool(i))
                anchor, = p._p.xpath(".//wp:anchor")
                self.assertTrue(anchor.find(qn("wp:wrapNone")) is not None)
                for axis in ("H", "V"):
                    pos = anchor.find(qn("wp:position" + axis))
                    self.assertEqual(pos.get("relativeFrom"), "page")
                    self.assertLessEqual(int(pos.findtext(qn("wp:posOffset"))), Pt(.13))
                extent = anchor.find(qn("wp:extent"))
                for axis, mm in (("cx", 210), ("cy", 297)):
                    self.assertLess(abs(int(extent.get(axis)) - Mm(mm)), Pt(.3))
                rid, = p._p.xpath(".//a:blip/@r:embed")
                data = archive.read(str(p.part.related_parts[rid].partname).lstrip("/"))
                with (Image.open(BytesIO(data)) as picture, closing(original[i]) as page,
                      closing(page.render(scale=300/72)) as bitmap, bitmap.to_pil() as expected):
                    self.assertEqual(picture.size, expected.size)
                    self.assertIsNone(ImageChops.difference(picture, expected).getbbox())

    def test_hidden_folios_without_rasterizing_editable_forms(self):
        doc = create(True)
        for i in range(2):
            p = doc.add_paragraph(f"Form {i+1}", style="GOSTForm")
            p.paragraph_format.page_break_before = bool(i)
        finish_forms(doc, 2)
        doc.add_heading("Body", level=1)
        self.assertEqual(len(doc.paragraphs), 3)
        first, body = doc.sections
        self.assertEqual(first.left_margin, body.left_margin)
        self.assertFalse(first._sectPr.xpath("w:footerReference"))
        self.assertFalse(body.footer.is_linked_to_previous)
        self.assertFalse(doc._element.xpath("//w:drawing|//w:pgNumType/@w:start"))
        self.assertTrue(doc.paragraphs[1]._p.xpath("w:pPr/w:sectPr"))

    def test_validate_prefix_length(self):
        doc = create(True)
        append_fixed_forms(doc, self.source, 0)
        self.assertFalse(suggest_fixed(self.source, 0))
        self.assertFalse(suggest_fixed(self.source, 2))
        for count in (-1, 3):
            with self.assertRaises(ValueError):
                append_fixed_forms(doc, self.source, count)
            with self.assertRaises(ValueError):
                suggest_fixed(self.source, count)
        self.assertEqual(len(doc.sections), 1)
        self.assertFalse(doc.paragraphs)

    @unittest.skipUnless(shutil.which("typst"), "Requires typst compiler")
    def test_detect_placed_pdf_and_scans_but_not_small_illustrations(self):
        with Image.new("RGB", (210, 297), "navy") as image:
            image.save(self.root / "scan.png")
            image.save(self.root / "scan.jpg")
        for name in ("forms.pdf", "scan.png", "scan.jpg"):
            with self.subTest(name=name):
                source = self.root / "report.typ"
                source.write_text(
                    '#set page(paper: "a4", margin: 0pt)\n'
                    f'#image("{name}", width: 30mm)\n#pagebreak()\n'
                    f'#place(top + left, dx: 5mm, dy: 6mm, image("{name}", width: 200mm))\n',
                    encoding="utf-8")
                subprocess.run(["typst", "compile", str(source)], check=True, timeout=30)
                self.assertFalse(suggest_fixed(source.with_suffix(".pdf"), 1))
                self.assertTrue(suggest_fixed(source.with_suffix(".pdf"), 2))

    @unittest.skipUnless(shutil.which("typst"), "Requires typst compiler")
    def test_auto_prefix_and_first_numbered_page(self):
        from typst_office.word_native import generate

        with Image.new("RGB", (210, 297), "navy") as image:
            image.save(self.root / "scan.png")
        source = self.root / "paper.typ"
        source.write_text(
            '#set page(paper: "a4", margin: 0pt)\n'
            '#image("forms.pdf", width: 210mm)\n#pagebreak()\n'
            '#image("scan.png", width: 210mm)\n#pagebreak()\n'
            '= Body\n\nEditable text.', encoding="utf-8")
        subprocess.run(["typst", "compile", str(source)], check=True, timeout=30)
        dest = source.with_suffix(".docx")
        checks = generate(source.with_suffix(".pdf"), dest, [], form_pages=2)
        self.assertEqual(checks["form_mode"], "fixed")
        self.assertEqual(checks["stats"]["first_numbered_page"], 3)
        self.assertEqual(checks["errors"], [])
        self.assertEqual(Document(dest).paragraphs[-1].text, "Editable text.")
