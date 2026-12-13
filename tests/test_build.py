"""Integration with the actual Typst compiler; no GUI required."""
import shutil
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile

from docx import Document
from docx.shared import Mm
from lxml import etree
from pptx import Presentation
from typst_office.build import build
from typst_office.word_check import check_docx


EXAMPLES = Path(__file__).resolve().parents[1] / "examples"
NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
      "m": "http://schemas.openxmlformats.org/officeDocument/2006/math"}


@unittest.skipUnless(shutil.which("typst"), "Requires typst compiler")
class Build(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.dest = Path(tmp.name) / "output"

    def test_record(self):
        data = build(EXAMPLES / "record.typ", "docx", self.dest, engine="none")
        self.assertEqual(data["errors"], [])
        self.assertEqual(data["structure"]["stats"]["equations"], 1)
        file = self.dest / "export.docx"
        with ZipFile(file) as z:
            xml = etree.fromstring(z.read("word/document.xml"))
            self.assertTrue(xml.xpath("//m:f", namespaces=NS))
            self.assertTrue(xml.xpath("//w:hyperlink", namespaces=NS))
            self.assertFalse(xml.xpath("//w:drawing | //w:txbxContent", namespaces=NS))
        doc = Document(file)
        self.assertEqual(doc.tables[0].cell(1,1).text, "18")
        self.assertIn("Результаты серии", " ".join(p.text for p in doc.paragraphs))
        doc.tables[0].cell(1,1).paragraphs[0].runs[0].text = "19"
        p = next(p for p in doc.paragraphs if p.style.name == 'Normal')
        self.assertIn("восемнадцать", p.text)
        self.assertIn("Результаты", p.text)
        p.paragraph_format.first_line_indent = Mm(0)
        doc.save(file)
        self.assertEqual(Document(file).tables[0].cell(1,1).text, "19")
        self.assertTrue(check_docx(file, title_page=False)["errors"])
        with self.assertRaises(FileExistsError):
            build(EXAMPLES / "record.typ", "docx", self.dest, engine="none")

    def test_talk(self):
        data = build(EXAMPLES / "talk.typ", "pptx", self.dest, engine="none")
        self.assertEqual(data["errors"], [])
        presentation = Presentation(self.dest / "export.pptx")
        self.assertEqual(len(presentation.slides), 2)
        for slide in presentation.slides:
            self.assertTrue(any(s.has_text_frame and s.text.strip() for s in slide.shapes))
            for shape in slide.shapes:
                if shape.has_text_frame:
                    for p in shape.text_frame.paragraphs:
                        self.assertTrue(all(r.font.name == "Libertinus Serif" for r in p.runs))

    def test_unsupported(self):
        with self.assertRaisesRegex(ValueError, "ODT"):
            build(EXAMPLES / "record.typ", "odt", self.dest, engine="microsoft")
        with self.assertRaisesRegex(ValueError, "бланков"):
            build(EXAMPLES / "record.typ", "docx", self.dest, engine="none", form_pages=12)
        self.assertFalse(self.dest.exists())

    def test_pixel_diff_does_not_replace_validation(self):
        def fake(office, engine):
            output = office.with_name("render.pdf")
            shutil.copyfile(office.with_name("reference.pdf"), output)
            return output, "Test"
        with (patch('typst_office.build.render', side_effect=fake),
              patch('typst_office.build._proof', return_value={'same_raster': False}),
              patch('typst_office.content_check.check_render', return_value={'errors': []})):
            data = build(EXAMPLES / "record.typ", "docx", self.dest)
            self.assertEqual(data["errors"], [])
            self.assertFalse(data["renderings"]["libreoffice"]["same_raster"])
