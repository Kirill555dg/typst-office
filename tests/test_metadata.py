"""Inspect generated packages independently of the extractor's own audit."""
from contextlib import redirect_stdout
from io import StringIO
import json
from pathlib import Path
import shutil
import tempfile
import unittest
from zipfile import ZipFile

from docx import Document
from lxml import etree
from pptx import Presentation
from pypdf import PdfReader, PdfWriter
from pypdf.generic import NameObject, TextStringObject

from typst_office.build import build
from typst_office.cli import main
from typst_office.metadata import from_pdf, render_warnings, verify
from typst_office.office import convert
from typst_office.word_check import check_docx


class Properties(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.pdf = self.root / "source.pdf"
        writer = PdfWriter()
        writer.add_blank_page(220, 210)
        writer.root_object[NameObject("/Lang")] = TextStringObject("fr-CA")
        writer.add_metadata({"/Title": "Mesure & <contrôle>", "/Author": "Auteur fictif",
                             "/Subject": "Résultats", "/Keywords": "mesure, contrôle",
                             "/CreationDate": "D:20260101120000+03'00'",
                             "/ModDate": "D:20260203123000Z"})
        writer.write(self.pdf)
        self.meta = from_pdf(PdfReader(self.pdf))

    def test_blank_templates_are_not_document_history(self):
        for suffix in ("docx", "pptx", "odt"):
            with self.subTest(suffix=suffix):
                file = self.root / ("test." + suffix)
                result = convert(self.pdf, file, "faithful", 72)
                self.assertEqual(result["errors"], [])
                with ZipFile(file) as z:
                    self.assertFalse(any("thumbnail.jpeg" in x for x in z.namelist()))
                    if suffix == "odt":
                        self.assertEqual(z.infolist()[0].filename, "mimetype")
                        self.assertEqual(z.infolist()[0].compress_type, 0)
                        root = etree.fromstring(z.read("meta.xml")).find("{*}meta")
                        self.assertEqual(root.findtext("{*}initial-creator"), "Auteur fictif")
                        self.assertIsNone(root.find("{*}creator"))
                        self.assertEqual(root.findtext("{*}creation-date"), "2026-01-01T09:00:00Z")
                        self.assertEqual(root.findtext("{*}date"), "2026-02-03T12:30:00Z")
                        self.assertTrue(root.findtext("{*}generator").startswith("typst-office "))
                    else:
                        app = etree.fromstring(z.read("docProps/app.xml"))
                        self.assertTrue(app.findtext("{*}Application").startswith("typst-office "))
                        self.assertIsNone(app.find("{*}TotalTime"))
                        root = etree.fromstring(z.read("docProps/core.xml"))
                        self.assertEqual(root.findtext("{*}creator"), "Auteur fictif")
                        self.assertEqual(root.findtext("{*}created"), "2026-01-01T09:00:00Z")
                        self.assertEqual(root.findtext("{*}modified"), "2026-02-03T12:30:00Z")
                        self.assertIsNone(root.find("{*}lastModifiedBy"))
                        self.assertIsNone(root.find("{*}revision"))
                        self.assertNotIn(b"thumbnail", z.read("_rels/.rels"))
                    self.assertEqual(root.findtext("{*}title"), "Mesure & <contrôle>")
                    self.assertEqual(root.findtext("{*}language"), "fr-CA")
                    self.assertEqual(root.findtext("{*}description"), "Résultats")

    def test_check_changed_author_without_disclosing_values(self):
        file = self.root / "test.docx"
        convert(self.pdf, file, "faithful", 72)
        document = Document(file)
        document.core_properties.author = "Private replacement"
        document.save(file)
        output = StringIO()
        with redirect_stdout(output):
            status = main(["check-metadata", str(file), "--reference", str(self.pdf)])
        self.assertEqual(status, 1)
        self.assertIn("dc:creator", output.getvalue())
        self.assertNotIn("Private replacement", output.getvalue())
        self.assertNotIn("Auteur fictif", output.getvalue())

    def test_template_warning_without_reference(self):
        file = self.root / "template.docx"
        document = Document()
        document.add_paragraph("Just a test")
        document.save(file)
        self.assertTrue(any("python-docx" in s for s in check_docx(file)["warnings"]))

    def test_roundtrip_metadata_is_diagnostic(self):
        self.assertEqual(render_warnings(self.meta, self.pdf), [])
        writer = PdfWriter()
        writer.add_blank_page(220, 210)
        writer.write(self.root / "other.pdf")
        warnings = render_warnings(self.meta, self.root / "other.pdf")
        self.assertEqual(len(warnings), 3)
        self.assertNotIn("Auteur fictif", repr(warnings))

    @unittest.skipUnless(shutil.which("typst"), "Requires typst compiler")
    def test_native_fields_and_mixed_languages(self):
        for kind in ("docx", "pptx"):
            with self.subTest(kind=kind):
                src = self.root / "input.typ"
                src.write_text(
                    '#set text(lang:"ru",region:"RU",size:14pt)\n'
                    '#set document(title:"Пример",author:("Автор А", "Автор Б"),'
                    'description:"Проверка",keywords:("раз","два"),date:none)\n'
                    '= Сведения\nОписание теста на русском языке с фрагментом '
                    '#text(lang:"en", region:"GB")[green tea].\n\n'
                    '#figure(table(columns: 2, [Продукт], [#text(lang:"de", region:"DE")[Apfel]]),'
                    'caption: [Список товаров])', encoding="utf-8")
                dest = self.root / kind
                data = build(src, kind, dest, engine="none")
                office = dest / ("export." + kind)
                self.assertNotIn("Автор А", json.dumps(data["metadata"], ensure_ascii=False))
                self.assertFalse(data["metadata"]["errors"])
                self.assertFalse(verify(office, from_pdf(PdfReader(dest / "reference.pdf")))["errors"])
                with ZipFile(office) as z:
                    core = etree.fromstring(z.read("docProps/core.xml"))
                    self.assertEqual(core.findtext("{*}creator"), "Автор А, Автор Б")
                    self.assertEqual(core.findtext("{*}keywords"), "раз, два")
                    self.assertEqual(core.findtext("{*}language"), "ru-RU")
                    self.assertIsNone(core.find("{*}created"))
                    self.assertIsNone(core.find("{*}modified"))
                    for part in z.namelist():
                        if part.endswith(".xml"):
                            self.assertNotIn(b"en-US", z.read(part), part)
                    if kind == "docx":
                        doc = Document(office)
                        self.assertIn("green tea", doc.paragraphs[1].text)
                        self.assertIn("en-GB", doc.paragraphs[1]._p.xml)
                        self.assertIn("de-DE", doc.tables[0].cell(0, 1)._tc.xml)
                    else:
                        self.assertEqual(len(Presentation(office).slides), 1)
                        self.assertIn(b"en-GB", z.read("ppt/slides/slide1.xml"))
                        self.assertIn(b"de-DE", z.read("ppt/slides/slide1.xml"))

    def test_unspecified_properties_stay_absent(self):
        writer = PdfWriter()
        writer.add_blank_page(220, 210)
        writer.write(self.pdf)
        file = self.root / "blank.pptx"
        convert(self.pdf, file, "faithful", 72)
        with ZipFile(file) as z:
            self.assertEqual(len(etree.fromstring(z.read("docProps/core.xml"))), 0)
            self.assertNotIn(b'en-US', z.read("ppt/presentation.xml"))
