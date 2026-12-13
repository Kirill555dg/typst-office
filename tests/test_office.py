"""Small self-contained fixtures for the public Office conversion API."""

import io
import tempfile
import unittest
from unittest.mock import patch
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from docx.oxml.ns import qn
from PIL import Image, ImageChops
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
import pypdfium2 as pdfium

from pdf_proof.office import convert


def example(path, *, rotated=False, blank=False, stream=None, font=b"Helvetica"):
    """Two tiny PDF pages with text, a blue marker and a built-in font."""
    blue = b"0 0 1 rg 15 15 30 25 re f\n"
    text = (b"0.2 0.3 0.4 rg BT /F 14 Tf 25 160 Td (Editable example for a simple) Tj "
            b"0 -18 Td (paragraph.) Tj ET\n")
    content = blue if blank else blue + (text if stream is None else stream)
    sheet = (b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 320 200] "
             b"/Resources << /Font << /F 5 0 R >> >> /Contents 6 0 R ")
    objects = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"<< /Type /Pages /Count 2 /Kids [3 0 R 4 0 R] >>",
        sheet + (b"/Rotate 90 " if rotated else b"") + b">>",
        sheet + b">>",
        b"<< /Type /Font /Subtype /Type1 /BaseFont /%s >>" % font,
        b"<< /Length %d >>\nstream\n" % len(content) + content + b"endstream",
    ]
    doc = bytearray(b"%PDF-1.4\n")
    offsets = []
    for i, body in enumerate(objects, 1):
        offsets.append(len(doc))
        doc += b"%d 0 obj\n" % i + body + b"\nendobj\n"
    start = len(doc)
    doc += b"xref\n0 7\n0000000000 65535 f \n"
    for off in offsets:
        doc += b"%010d 00000 n \n" % off
    doc += b"trailer << /Size 7 /Root 1 0 R >>\nstartxref\n%d\n%%%%EOF\n" % start
    path.write_bytes(doc)


def first_picture(dest):
    with ZipFile(dest) as z:
        image = next(p for p in z.namelist() if "/media/" in p)
        return Image.open(io.BytesIO(z.read(image))).convert("RGB")


class OfficeTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.src = self.root / "example.pdf"
        example(self.src)
        self.original = self.src.read_bytes()

    def export(self, suffix, mode="editable"):
        dest = self.root / (mode + "." + suffix)
        convert(self.src, dest, mode, 144)
        return dest

    def test_faithful_keeps_exact_pdfium_render(self):
        with pdfium.PdfDocument(self.src) as pdf:
            page = pdf[0]
            bitmap = page.render(scale=2)
            expected = bitmap.to_pil().convert("RGB")
            bitmap.close()
            page.close()
        for suffix in ("docx", "pptx"):
            with self.subTest(suffix=suffix):
                dest = self.export(suffix, "faithful")
                actual = first_picture(dest)
                self.assertEqual(expected.size, actual.size)
                self.assertIsNone(ImageChops.difference(actual, expected).getbbox())
                if suffix == "pptx":
                    doc = Presentation(dest)
                    self.assertEqual(len(doc.slides), 2)
                    for slide in doc.slides:
                        self.assertEqual([s.shape_type for s in slide.shapes], [MSO_SHAPE_TYPE.PICTURE])
                else:
                    doc = Document(dest)
                    self.assertEqual(len(doc._element.xpath("//wp:anchor")), 2)
                    self.assertFalse(doc._element.xpath("//w:t"))
        self.assertEqual(self.original, self.src.read_bytes())

    def test_editable_removes_replaced_text_from_picture(self):
        for suffix in ("docx", "pptx"):
            with self.subTest(suffix=suffix):
                dest = self.export(suffix)
                image = first_picture(dest)
                self.assertEqual(image.getpixel((40, 350)), (0, 0, 255))
                self.assertEqual(image.crop((0, 0, 640, 200)).getextrema(), ((255, 255),) * 3)
        self.assertEqual(self.original, self.src.read_bytes())

    def test_pptx_edit_roundtrip(self):
        dest = self.export("pptx")
        d = Presentation(dest)
        self.assertEqual(len(d.slides), 2)
        box, = [s for s in d.slides[0].shapes if s.has_text_frame]
        self.assertIn("Editable example", box.text)
        self.assertEqual(len(box.text_frame.paragraphs), 2)
        self.assertAlmostEqual(box.left.pt, 25, places=2)
        r = box.text_frame.paragraphs[0].runs[0]
        self.assertAlmostEqual(r.font.size.pt, 14)
        r.text = "Replacement"
        d.save(dest)
        self.assertEqual(Presentation(dest).slides[0].shapes[1].text.splitlines()[0], "Replacement")

    def test_docx_edit_roundtrip(self):
        dest = self.export("docx")
        d = Document(dest)
        boxes = d._element.xpath("//w:txbxContent")
        self.assertEqual(len(boxes), 4)
        t = next(boxes[0].iter(qn("w:t")))
        self.assertIn("Editable example", t.text)
        t.text = "Replacement"
        d.save(dest)
        self.assertEqual(next(Document(dest)._element.iter(qn("w:t"))).text, "Replacement")

    def test_flow_groups_text_into_real_paragraphs(self):
        d = Document(self.export("docx", "flow"))
        self.assertFalse(d._element.xpath("//w:txbxContent"))
        self.assertEqual([p.text for p in d.paragraphs], ["Editable example for a simple paragraph."] * 2)

    def test_image_only_and_rotation_have_explicit_fallback(self):
        for option in ("blank", "rotated"):
            with self.subTest(option=option):
                example(self.src, **{option: True})
                with self.assertWarnsRegex(UserWarning, "Page 1: 0 editable"):
                    d = Presentation(self.export("pptx"))
                self.assertEqual(len(d.slides[0].shapes), 1)
                self.assertEqual(d.slides[0].shapes[0].shape_type, MSO_SHAPE_TYPE.PICTURE)

    def test_word_justification_keeps_one_real_space_per_gap(self):
        # A PDF TJ adjustment stretches spaces, not the glyphs themselves.
        stream = (b"0 g BT /F 14 Tf 25 160 Td "
                  b"[(Three ) -180 (words ) -180 (here)] TJ ET")
        example(self.src, stream=stream)
        d = Document(self.export("docx"))
        first = d._element.xpath("//w:txbxContent")[0]
        self.assertEqual("".join(t.text for t in first.iter(qn("w:t"))), "Three words here")
        tracking = [int(x.get(qn("w:val"))) for x in first.iter(qn("w:spacing"))
                    if x.get(qn("w:val")) is not None]
        self.assertEqual(tracking, [50, 50])

    def test_colored_code_keeps_one_line_after_comma(self):
        # The comma has narrow ink even though the glyph advance is 8.4 pt.
        stream = (b"BT /F 14 Tf 0 g 25 160 Td (check\\050a,) Tj "
                  b"0.3 0.1 0.4 rg 75.6 0 Td (total\\051) Tj ET")
        example(self.src, stream=stream, font=b"Courier")
        slide = Presentation(self.export("pptx")).slides[0]
        runs = [s for s in slide.shapes if s.has_text_frame]
        self.assertEqual([s.text for s in runs], ["check(a, total)"])
        self.assertEqual(len(runs[0].text_frame.paragraphs[0].runs), 2)

    def test_substitute_family_preserves_courier_spacing_and_columns(self):
        # The PDF specifies Courier even if the host has no Courier family.
        with patch.object(pdfium.PdfFont, "get_family_name", return_value="Chrom Fixed OTF"):
            for advance, expected in ((b"75.6", ["check(a, total)"]), (b"140", ["check(a,", "total)"])):
                with self.subTest(advance=advance):
                    stream = (b"BT /F 14 Tf 0 g 25 160 Td (check\\050a,) Tj "
                              b"0.3 0.1 0.4 rg " + advance + b" 0 Td (total\\051) Tj ET")
                    example(self.src, stream=stream, font=b"Courier")
                    slide = Presentation(self.export("pptx")).slides[0]
                    boxes = [s for s in slide.shapes if s.has_text_frame]
                    self.assertEqual([s.text for s in boxes], expected)
                    runs = [r for s in boxes for r in s.text_frame.paragraphs[0].runs]
                    self.assertEqual(len(runs), 2)
                    self.assertNotEqual(runs[0].font.color.rgb, runs[1].font.color.rgb)

    def test_bad_arguments(self):
        for suffix, mode, dpi in (("md", "editable", 96), ("pptx", "flow", 96),
                                  ("docx", "bad", 96), ("docx", "editable", 0)):
            with self.subTest(suffix=suffix, mode=mode, dpi=dpi), self.assertRaises(ValueError):
                convert(self.src, self.root / ("bad." + suffix), mode, dpi)


if __name__ == "__main__":
    unittest.main()
