"""Integrity of the editor's PDF when only document properties may change."""
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from pypdf import PdfWriter
from pypdf.annotations import Link, Text
from pypdf.generic import (ArrayObject, DecodedStreamObject, DictionaryObject,
                           NameObject, NumberObject, TextStringObject)

from typst_office.pdf_integrity import verify_integrity


def _fixture(path, *, target=1, uri="https://example.org/", note="note", bookmark="First",
             tag="en", span="ru", hidden="Secret", width=120, rotate=0, prefix=False,
             inherited=False, bookmark_page=0):
    pdf = PdfWriter()
    if prefix:  # Shift page and annotation numbers without changing any target.
        pdf._add_object(DictionaryObject())
    page = pdf.add_blank_page(width, 120)
    pdf.add_blank_page(120, 120)
    page.rotate(rotate)
    pdf.add_annotation(0, Link(rect=(2, 2, 15, 15), url=uri))
    pdf.add_annotation(0, Text(rect=(50, 50, 60, 60), text=note))
    page["/Annots"].append(pdf._add_object(DictionaryObject({
        NameObject("/Type"): NameObject("/Annot"), NameObject("/Subtype"): NameObject("/Link"),
        NameObject("/Rect"): ArrayObject(map(NumberObject, (5, 6, 8, 10))),
        NameObject("/Dest"): ArrayObject([pdf.pages[target].indirect_reference, NameObject("/Fit")]),
    })))
    pdf.add_outline_item(title=bookmark, page_number=bookmark_page)
    pdf.root_object[NameObject("/StructTreeRoot")] = DictionaryObject({
        NameObject("/Type"): NameObject("/StructTreeRoot"),
        NameObject("/K"): DictionaryObject({
            NameObject("/S"): NameObject("/Span"), NameObject("/K"): NumberObject(0),
            NameObject("/Lang"): TextStringObject(tag), NameObject("/Pg"): page.indirect_reference,
        }),
    })
    page[NameObject("/Resources")] = DictionaryObject({
        NameObject("/Font"): DictionaryObject({NameObject("/F"): DictionaryObject({
            NameObject("/Type"): NameObject("/Font"), NameObject("/Subtype"): NameObject("/Type1"),
            NameObject("/BaseFont"): NameObject("/Helvetica"),
        })}),
    })
    stream = DecodedStreamObject()
    stream.set_data((f"/Span <</MCID 0 /Lang ({span})>> BDC "
                     f"BT /F 10 Tf 10 90 Td (Text) Tj 3 Tr ({hidden}) Tj ET EMC").encode())
    page[NameObject("/Contents")] = pdf._add_object(stream)
    if inherited:
        pdf.root_object["/Pages"][NameObject("/MediaBox")] = page.pop("/MediaBox")
    pdf.write(str(path))


class Integrity(unittest.TestCase):
    def setUp(self):
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.old = Path(folder.name) / "old.pdf"
        self.new = Path(folder.name) / "new.pdf"
        _fixture(self.old)

    def test_object_numbers_may_change(self):
        _fixture(self.new, prefix=True)
        verify_integrity(self.old, self.new)

    def test_metadata_and_inherited_box(self):
        _fixture(self.old, inherited=True)
        pdf = PdfWriter(str(self.old), incremental=True)
        pdf.add_metadata({"/Subject": "Тема"})
        pdf.root_object[NameObject("/Lang")] = TextStringObject("ru")
        pdf.write(str(self.new))
        checks = verify_integrity(self.old, self.new)
        self.assertEqual(checks["pages"], 2)
        self.assertEqual(checks["dpi"], 144)
        self.assertEqual(checks["changed_pixels"], 0)

    def test_invisible_changes_block_publication(self):
        for changes in (dict(target=0), dict(uri="https://example.org/2"), dict(note="note2"),
                        dict(bookmark="Second"), dict(tag="ru"), dict(span="en"),
                        dict(hidden="Changed"), dict(width=119.999999), dict(rotate=180),
                        dict(bookmark_page=1)):
            with self.subTest(**changes):
                _fixture(self.new, **changes)
                with self.assertRaises(ValueError) as raised:
                    verify_integrity(self.old, self.new)
                self.assertNotIn("Secret", str(raised.exception))

    def test_page_count_change_blocks_publication(self):
        pdf = PdfWriter(clone_from=str(self.old))
        pdf.add_blank_page(120, 120)
        pdf.write(str(self.new))
        with self.assertRaises(ValueError):
            verify_integrity(self.old, self.new)

    def test_raster_mismatch_blocks_publication(self):
        with patch("typst_office.pdf_integrity._raster", side_effect=[b"old", b"new"]):
            with self.assertRaises(ValueError):
                verify_integrity(self.old, self.old)

    def test_failure_does_not_disclose_path(self):
        with self.assertRaises(ValueError) as raised:
            verify_integrity(self.old, self.new)
        self.assertNotIn(str(self.new), str(raised.exception))
