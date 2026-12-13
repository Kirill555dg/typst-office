"""Regression cases for Office metadata loss, independent of installed editors."""
import hashlib
import json
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

from lxml import etree as xml
from pypdf import PdfReader, PdfWriter
from pypdf.generic import DecodedStreamObject, NameObject, TextStringObject

from typst_office.metadata import from_pdf
from typst_office.pdf_metadata import inspect_render


def sample(path, lang="", info=None, xmp=None, inline=None):
    writer = PdfWriter()
    page = writer.add_blank_page(150, 200)
    if lang:
        writer.root_object[NameObject("/Lang")] = TextStringObject(lang)
    if inline:
        stream = DecodedStreamObject()
        stream.set_data(f"/P << /Lang ({inline}) /MCID 0 >> BDC EMC".encode())
        page[NameObject("/Contents")] = writer._add_object(stream)
    if info:
        writer.add_metadata(info)
    if xmp:
        stream = DecodedStreamObject()
        stream[NameObject("/Type")] = NameObject("/Metadata")
        stream[NameObject("/Subtype")] = NameObject("/XML")
        stream.set_data(xmp)
        writer.root_object[NameObject("/Metadata")] = writer._add_object(stream)
    writer.write(str(path))


def packet(body):
    return ('<x:xmpmeta xmlns:x="adobe:ns:meta/">'
            '<rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">'
            '<rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/" '
            'xmlns:pdf="http://ns.adobe.com/pdf/1.3/">' + body +
            '</rdf:Description></rdf:RDF></x:xmpmeta>').encode()


class PdfMetadata(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.ref = self.root / "source.pdf"
        self.raw = self.root / "microsoft.pdf"
        self.fixed = self.root / "microsoft.metadata.pdf"

    def test_correct_span_cannot_hide_wrong_catalog_or_lost_subject(self):
        sample(self.ref, "ru", {"/Subject": "Пример"})
        sample(self.raw, "en", inline="ru")
        report = inspect_render(self.ref, self.raw)
        fields = report["metadata_check"]["fields"]
        self.assertEqual(fields["catalog.Lang"]["status"], "language_changed")
        self.assertEqual(fields["info.Subject"]["status"], "lost")
        self.assertEqual(report["metadata_check"]["structure"]["inline_languages"], 1)
        self.assertFalse(self.fixed.exists())
        self.assertNotIn("Пример", json.dumps(report, ensure_ascii=False))

    def test_fill_missing_packet_and_keep_renderer_provenance(self):
        sample(self.ref, "ru", {"/Title": "Текст <A> & Б", "/Keywords": "тест, export",
                                "/Subject": "Пример", "/Creator": "Source",
                                "/CreationDate": "D:20260101000000Z"})
        sample(self.raw, "en", {"/Creator": "Office", "/Producer": "Renderer"}, inline="fr")
        original, reference = self.raw.read_bytes(), self.ref.read_bytes()
        report = inspect_render(self.ref, self.raw, restore=True)
        copy = report["metadata_restore"]
        self.assertEqual(copy["status"], "restored")
        self.assertEqual(copy["file"], self.fixed.name)
        self.assertEqual(copy["sha256"], hashlib.sha256(self.fixed.read_bytes()).hexdigest())
        self.assertEqual(report["metadata_check"]["sha256"], hashlib.sha256(original).hexdigest())
        self.assertEqual(self.raw.read_bytes(), original)
        self.assertEqual(self.ref.read_bytes(), reference)
        self.assertEqual(copy["integrity"]["changed_pixels"], 0)
        self.assertEqual(copy["residual_fields"], [])
        self.assertIn("xmp.dc:language", copy["changed_fields"])
        self.assertEqual(copy["metadata_check"]["structure"]["inline_languages"], 1)
        self.assertFalse(copy["metadata_check"]["structure"]["tagged"])
        self.assertIn("language_changed", str(report["metadata_check"]))
        pdf = PdfReader(self.fixed)
        self.assertEqual(pdf.root_object["/Lang"], "ru")
        self.assertEqual(pdf.metadata["/Creator"], "Office")
        self.assertEqual(pdf.metadata["/Producer"], "Renderer")
        self.assertNotIn("/CreationDate", pdf.metadata)
        self.assertNotIn("/Author", pdf.metadata)
        self.assertEqual(pdf.metadata["/Subject"], "Пример")
        self.assertEqual(pdf.xmp_metadata.dc_title["x-default"], "Текст <A> & Б")
        self.assertEqual(pdf.xmp_metadata.dc_language, ["ru"])
        self.assertEqual(pdf.xmp_metadata.pdf_keywords, "тест, export")
        self.assertNotIn("Пример", json.dumps(report, ensure_ascii=False))
        self.assertEqual(inspect_render(self.ref, self.fixed, restore=True)["metadata_restore"]["status"],
                         "not_needed")
        self.assertFalse(self.fixed.with_suffix(".metadata.pdf").exists())

    def test_locales_extensions_authors_and_xmp_only_properties(self):
        xmp = packet('<dc:title><rdf:Alt><rdf:li xml:lang="x-default">Отчёт</rdf:li>'
                     '<rdf:li xml:lang="de">Bericht</rdf:li></rdf:Alt></dc:title>'
                     '<dc:creator><rdf:Seq><rdf:li>Writer, A</rdf:li><rdf:li>Другой</rdf:li>'
                     '</rdf:Seq></dc:creator><pdf:Keywords>Ключ</pdf:Keywords>')
        sample(self.ref, info={"/Author": "Writer, A, Другой"}, xmp=xmp)
        meta = from_pdf(PdfReader(self.ref))
        self.assertEqual((meta.title, meta.author, meta.keywords), ("Отчёт", "Writer, A, Другой", "Ключ"))
        sample(self.raw, xmp=packet('<dc:title><rdf:Alt><rdf:li xml:lang="x-default">Old</rdf:li>'
                                    '<rdf:li xml:lang="fr">Rapport</rdf:li></rdf:Alt></dc:title>'
                                    '<extra:field xmlns:extra="urn:extra">Kept</extra:field>'
                                    '<dc:subject><rdf:Bag><rdf:li>Tag</rdf:li></rdf:Bag></dc:subject>'))
        result = inspect_render(self.ref, self.raw, restore=True)
        self.assertEqual(result["metadata_restore"]["status"], "restored")
        pdf = PdfReader(self.fixed)
        self.assertEqual(pdf.metadata["/Title"], "Отчёт")
        self.assertEqual(pdf.xmp_metadata.dc_creator, ["Writer, A", "Другой"])
        self.assertEqual(pdf.xmp_metadata.dc_title, {"x-default": "Отчёт", "fr": "Rapport", "de": "Bericht"})
        self.assertEqual(pdf.xmp_metadata.dc_subject, ["Tag"])
        self.assertNotIn("/Subject", pdf.metadata)
        root = xml.fromstring(PdfReader(self.fixed).root_object["/Metadata"].get_data())
        self.assertEqual(root.findtext(".//{urn:extra}field"), "Kept")

    def test_comma_in_single_author_is_not_a_separator(self):
        sample(self.ref, info={"/Author": "Family, Given"})
        sample(self.raw)
        inspect_render(self.ref, self.raw, restore=True)
        self.assertEqual(PdfReader(self.fixed).xmp_metadata.dc_creator, ["Family, Given"])

    def test_absent_info_does_not_invent_producer(self):
        sample(self.ref, info={"/Title": "О документе"})
        writer = PdfWriter()
        writer.add_blank_page(150, 200)
        writer.metadata = None
        writer.write(self.raw)
        result = inspect_render(self.ref, self.raw, restore=True)
        self.assertEqual(result["metadata_restore"]["status"], "restored")
        self.assertEqual(dict(PdfReader(self.fixed).metadata), {"/Title": "О документе"})

    def test_regions_case_and_unexpected_properties(self):
        for source, rendered, status in (
            ("ru", "ru-RU", "region_added"), ("en-GB", "en", "region_removed"),
            ("en-GB", "en-US", "region_changed"), ("ru-RU", "RU-ru", "match"),
            ("ru", "en", "language_changed"), ("", "ru", "unexpected"), ("", "", "absent"),
            ("zh", "zh-Hant", "changed"), ("zh-Hant", "zh-Hant-TW", "region_added"),
        ):
            with self.subTest(source=source, rendered=rendered):
                sample(self.ref, source)
                sample(self.raw, rendered)
                report = inspect_render(self.ref, self.raw)
                self.assertEqual(report["metadata_check"]["fields"]["catalog.Lang"]["status"], status)
                self.assertEqual(bool(report["metadata_warnings"]), status not in ("match", "absent", "region_added"))

    def test_conflicting_reference_and_malformed_packets_block_copy(self):
        sample(self.raw, "ru")
        for xmp, key, status in (
            (packet("<dc:title>Other</dc:title>"), "info.Title", "conflict"),
            (b"<broken", "xmp.dc:title", "unverifiable"),
            (b'<!DOCTYPE test [<!ENTITY x "test">]>' + packet("&x;"), "xmp.dc:title", "unverifiable"),
        ):
            sample(self.ref, "en", {"/Title": "Private"}, xmp=xmp)
            report = inspect_render(self.ref, self.raw, restore=True)
            self.assertEqual(report["metadata_check"]["fields"][key]["status"], status)
            self.assertEqual(report["metadata_restore"]["status"], "failed")
            self.assertFalse(self.fixed.exists())
            self.assertNotIn("Private", str(report))
        sample(self.ref, "en")
        sample(self.raw, "ru", xmp=b"<broken")
        self.assertEqual(inspect_render(self.ref, self.raw, restore=True)["metadata_restore"]["status"], "failed")
        self.assertFalse(self.fixed.exists())

    def test_encrypted_and_signed_pdf_are_never_modified(self):
        sample(self.ref, "ru")
        for encrypted in (True, False):
            writer = PdfWriter()
            writer.add_blank_page(150, 200)
            if encrypted:
                writer.encrypt("sample")
            else:
                writer.root_object[NameObject("/DocMDP")] = NameObject("/Sig")
            writer.write(self.raw)
            before = self.raw.read_bytes()
            result = inspect_render(self.ref, self.raw, restore=True)
            self.assertEqual(result["metadata_restore"]["status"], "failed")
            self.assertFalse(self.fixed.exists())
            self.assertEqual(self.raw.read_bytes(), before)

    def test_existing_copy_and_integrity_failure(self):
        sample(self.ref, "ru")
        sample(self.raw, "en")
        with patch("typst_office.pdf_metadata.verify_integrity", side_effect=ValueError("Private")):
            result = inspect_render(self.ref, self.raw, restore=True)
        self.assertEqual(result["metadata_restore"]["status"], "failed")
        self.assertNotIn("Private", str(result))
        self.assertFalse(self.fixed.exists())
        self.fixed.write_bytes(b"keep")
        self.assertEqual(inspect_render(self.ref, self.raw, restore=True)["metadata_restore"]["status"], "failed")
        self.assertEqual(self.fixed.read_bytes(), b"keep")

    def test_conflict_visible_in_check_metadata(self):
        from contextlib import redirect_stdout
        from io import StringIO
        from typst_office.cli import main
        from typst_office.office import convert

        sample(self.ref, "ru", {"/Title": "Private A"}, packet("<dc:title>Private B</dc:title>"))
        doc = self.root / "example.docx"
        report = convert(self.ref, doc, "faithful", 72)
        self.assertTrue(report["reference_issues"])
        output = StringIO()
        with redirect_stdout(output):
            status = main(["check-metadata", str(doc), "--reference", str(self.ref)])
        self.assertEqual(status, 1)
        self.assertIn("Title", output.getvalue())
        self.assertNotIn("Private", output.getvalue())

    def test_secondary_languages_survive_catalog_correction(self):
        def languages(*items):
            body = "".join("<rdf:li>" + tag + "</rdf:li>" for tag in items)
            return "<dc:language><rdf:Bag>" + body + "</rdf:Bag></dc:language>"
        sample(self.ref, xmp=packet(languages("ru") + '<dc:title><rdf:Alt>'
                                    '<rdf:li xml:lang="ru">Отчёт</rdf:li>'
                                    '<rdf:li xml:lang="de">Bericht</rdf:li></rdf:Alt></dc:title>'))
        sample(self.raw, "en", xmp=packet(languages("en", "en-GB")), inline="en-GB")
        report = inspect_render(self.ref, self.raw, restore=True)
        self.assertEqual(report["metadata_restore"]["status"], "restored")
        fixed = PdfReader(self.fixed)
        self.assertEqual(fixed.root_object["/Lang"], "ru")
        self.assertEqual(fixed.metadata["/Title"], "Отчёт")
        self.assertEqual(fixed.xmp_metadata.dc_language, ["ru", "en-GB"])
