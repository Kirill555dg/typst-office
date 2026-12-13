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
from typst_office.odt_metadata import NS as ODT_NS
from typst_office.office import convert
from typst_office.word_check import check_docx


def _edit_properties(path, *, subject, generator=None):
    """Simulate a different producer without re-saving the document in Office."""
    with ZipFile(path) as archive:
        parts = [(part, archive.read(part)) for part in archive.infolist()]
    with ZipFile(path, "w") as archive:
        for part, data in parts:
            if part.filename in ("meta.xml", "docProps/core.xml", "docProps/app.xml"):
                root = etree.fromstring(data)
                if generator:
                    for prop in root.xpath('//*[local-name()="generator" or local-name()="Application"]'):
                        prop.text = generator
                if part.filename != "docProps/app.xml":
                    fields = root.find("{*}meta") if part.filename == "meta.xml" else root
                    for element in fields.findall("{*}subject"):
                        fields.remove(element)
                    if subject is not None:
                        etree.SubElement(fields, "{http://purl.org/dc/elements/1.1/}subject").text = subject
                data = etree.tostring(root)
            archive.writestr(part, data)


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
                    self.assertEqual(root.findtext("{*}subject"), "Résultats")

    def test_check_changed_or_missing_subject(self):
        for kind in ("docx", "pptx", "odt"):
            file = self.root / ("test." + kind)
            convert(self.pdf, file, "faithful", 72)
            for value in ("Private replacement", None):
                with self.subTest(kind=kind, value=value):
                    _edit_properties(file, subject=value, generator="typst-office 0.5.0")
                    original = file.read_bytes()
                    audit = verify(file, self.meta)
                    self.assertIn("dc:subject", str(audit["errors"]))
                    self.assertNotIn("Private replacement", str(audit))
                    self.assertNotIn("Résultats", str(audit))
                    self.assertEqual(file.read_bytes(), original)

    def test_previous_export_has_description_but_no_subject(self):
        for kind in ("docx", "pptx", "odt"):
            with self.subTest(kind=kind):
                file = self.root / ("old." + kind)
                convert(self.pdf, file, "faithful", 72)
                _edit_properties(file, subject=None, generator="typst-office 0.4.0")
                output = StringIO()
                with redirect_stdout(output):
                    status = main(["check-metadata", str(file), "--reference", str(self.pdf)])
                self.assertEqual(status, 0)
                warnings = json.loads(output.getvalue())["warnings"]
                self.assertIn("0.4.0", str(warnings))
                self.assertIn("dc:subject", str(warnings))
                self.assertIn("dc:description", str(warnings))
                self.assertNotIn("Résultats", output.getvalue())
                self.assertIn("dc:subject", str(verify(file, self.meta, generated=True)["errors"]))
                _edit_properties(file, subject="different")
                self.assertIn("dc:subject", str(verify(file, self.meta)["errors"]))

    def test_document_languages_in_properties_and_base_styles(self):
        for lang in ("ru", "ru-RU", "en-GB"):
            writer = PdfWriter()
            writer.add_blank_page(220, 210)
            writer.root_object[NameObject("/Lang")] = TextStringObject(lang)
            writer.write(self.pdf)
            for kind in ("docx", "pptx", "odt"):
                with self.subTest(lang=lang, kind=kind):
                    file = self.root / (lang + "." + kind)
                    convert(self.pdf, file, "faithful", 72)
                    with ZipFile(file) as package:
                        meta = etree.fromstring(package.read("meta.xml" if kind == "odt" else "docProps/core.xml"))
                        self.assertEqual(meta.findtext(".//{*}language"), lang)
                        self.assertIsNone(meta.find(".//{*}description"))
                        self.assertIsNone(meta.find(".//{*}subject"))
                        if kind == "docx":
                            styles = etree.fromstring(package.read("word/styles.xml"))
                            base = styles.find("{*}docDefaults/{*}rPrDefault/{*}rPr/{*}lang")
                            w = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
                            self.assertEqual(base.get(w + "val"), lang)
                        elif kind == "pptx":
                            styles = etree.fromstring(package.read("ppt/presentation.xml"))
                            base = styles.find("{*}defaultTextStyle/{*}defPPr/{*}defRPr")
                            self.assertEqual(base.get("lang"), lang)
                        else:
                            styles = etree.fromstring(package.read("styles.xml"))
                            base = styles.find("{*}styles/{*}default-style/{*}text-properties")
                            fo = "{urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0}"
                            self.assertEqual(base.get(fo + "language"), lang.split("-")[0])
                            self.assertEqual(base.get(fo + "country", ""), lang.partition("-")[2])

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
        self.assertEqual(len(warnings), 5)
        self.assertNotIn("Auteur fictif", repr(warnings))

    @unittest.skipUnless(shutil.which("typst"), "Requires typst compiler")
    def test_native_fields_and_mixed_languages(self):
        kinds = ["docx", "pptx"]
        if shutil.which("soffice") or shutil.which("libreoffice"):
            kinds.append("odt")
        for kind in kinds:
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
                    if kind == "odt":
                        fields = etree.fromstring(z.read("meta.xml")).find("{*}meta")
                        self.assertEqual(fields.findtext("{*}subject"), "Проверка")
                        self.assertEqual(fields.findtext("{*}description"), "Проверка")
                        self.assertIsNone(fields.find("{*}creation-date"))
                        self.assertIsNone(fields.find("{*}date"))
                        content = etree.fromstring(z.read("content.xml"))
                        for sample, language, region in (("green tea", "en", "GB"), ("Apfel", "de", "DE")):
                            styles = content.xpath("//text:span[text()=$sample]/@text:style-name",
                                                   sample=sample, namespaces=ODT_NS)
                            self.assertTrue(styles)
                            self.assertTrue(content.xpath(
                                "//style:style[@style:name=$name]/style:text-properties"
                                "[@fo:language=$language and @fo:country=$region]",
                                name=styles[0], language=language, region=region, namespaces=ODT_NS))
                        continue
                    core = etree.fromstring(z.read("docProps/core.xml"))
                    self.assertEqual(core.findtext("{*}creator"), "Автор А, Автор Б")
                    self.assertEqual(core.findtext("{*}keywords"), "раз, два")
                    self.assertEqual(core.findtext("{*}language"), "ru-RU")
                    self.assertEqual(core.findtext("{*}subject"), "Проверка")
                    self.assertEqual(core.findtext("{*}description"), "Проверка")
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
