"""Small programmatic form fixtures. No proprietary artwork or real names."""
from io import BytesIO
from pathlib import Path
import shutil
import subprocess
from tempfile import TemporaryDirectory
import unittest
from zipfile import ZipFile

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.shared import Mm, Pt
from PIL import Image, ImageDraw
from pypdf import PdfReader, PdfWriter
from pypdf.generic import DecodedStreamObject, DictionaryObject, NameObject, NumberObject

from typst_office.word_forms import append_form


def _form(path, *, full_image=False, blank=False, rotate=False, wrappers=()):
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
        for matrix in wrappers:
            content.update({
                NameObject("/Type"): NameObject("/XObject"),
                NameObject("/Subtype"): NameObject("/Form"),
                NameObject("/BBox"): page.mediabox,
                NameObject("/Resources"): page[NameObject("/Resources")],
            })
            page[NameObject("/Resources")] = DictionaryObject({
                NameObject("/XObject"): DictionaryObject({NameObject("/Sheet"): writer._add_object(content)}),
            })
            content = DecodedStreamObject()
            content.set_data(b"q " + matrix + b" cm /Sheet Do Q")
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
        for side in "LRTB":
            self.assertEqual(result.inline_shapes[0]._inline.get("dist" + side), "0")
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

    def test_nested_transforms_apply_once_to_text_image_and_rules(self):
        # The inner offset is scaled by the outer form. The outer offset is not.
        _form(self.pdf, wrappers=(b"1 0 0 1 32 12", b"0.8 0 0 0.8 60 6"))
        append_form(self.doc, self.pdf, 0)
        left = self.doc.sections[0].left_margin.pt
        emblem, title, signature = self.doc.paragraphs
        self.assertAlmostEqual(self.doc.inline_shapes[0].width.pt, 48 * .8, places=1)
        self.assertAlmostEqual(emblem.paragraph_format.left_indent.pt + left,
                               (295 + 32) * .8 + 60, places=1)
        self.assertAlmostEqual(emblem.paragraph_format.space_before.pt,
                               841.89 - (758 + 12) * .8 - 6 - self.doc.sections[0].top_margin.pt,
                               places=1)
        self.assertEqual(title.text, "Study")
        self.assertAlmostEqual(title.paragraph_format.left_indent.pt + left,
                               (310 + 32) * .8 + 60, places=1)
        self.assertEqual(title.runs[0].font.size.pt, 11)
        leaders = signature._p.xpath('.//w:tab[@w:leader="underscore"]/@w:pos')
        self.assertEqual(len(leaders), 1)
        self.assertAlmostEqual(int(leaders[0]) / 20 + left, (392.5 + 32) * .8 + 60, places=1)

    @unittest.skipUnless(shutil.which("typst"), "Typst not installed")
    def test_typst_embedded_page_and_untransformed_sibling(self):
        _form(self.pdf)
        source = self.pdf.with_name("demo.typ")
        source.write_text(
            '#set page(paper: "a4", margin: 0pt)\n'
            '#place(top + left, dx: 5mm, dy: 6mm, image("form.pdf", width: 200mm))\n'
            '#place(top + left, dx: 100pt, dy: 455pt, text(14pt, [Direct]))',
            encoding="utf-8")
        subprocess.run(["typst", "compile", str(source)], check=True, timeout=30)
        append_form(self.doc, source.with_suffix(".pdf"), 0)
        self.doc.save(self.path)
        result = Document(self.path)
        _, title, signature, direct = result.paragraphs
        self.assertEqual(title.text, "Study")
        self.assertEqual(title.runs[0].font.size.pt, 13.5)
        self.assertEqual(signature.text.split(), ["Supervisor", "Reviewer"])
        self.assertAlmostEqual(result.inline_shapes[0].height.pt, 48 * 200 / 210, places=1)
        self.assertEqual(direct.text, "Direct")
        self.assertEqual(direct.runs[0].font.size.pt, 14)
        self.assertAlmostEqual(direct.paragraph_format.left_indent.pt + result.sections[0].left_margin.pt,
                               100, places=1)

    @unittest.skipUnless(shutil.which("typst"), "Typst not installed")
    def test_typst_emblem_preserves_soft_mask_in_embedded_form(self):
        # Black RGB outside the mark must be invisible. Partial alpha matters
        # along the edges of a seal, so flattening onto white is insufficient.
        emblem = self.pdf.with_suffix(".png")
        with Image.new("RGBA", (120, 80), (0, 0, 0, 0)) as source:
            draw = ImageDraw.Draw(source)
            draw.rectangle((20, 20, 59, 59), fill=(40, 140, 200, 255))
            draw.rectangle((60, 20, 99, 59), fill=(100, 150, 240, 128))
            source.save(emblem)
        form = self.pdf.with_suffix(".typ")
        form.write_text('#set page(paper: "a4", margin: 30mm)\n'
                        '#image("form.png", width: 55.35pt)\n\nStudy', encoding="utf-8")
        subprocess.run(["typst", "compile", str(form)], check=True, timeout=30)
        objects = PdfReader(self.pdf).pages[0]["/Resources"]["/XObject"]
        self.assertTrue(any("/SMask" in obj.get_object() for obj in objects.values()))
        demo = form.with_name("demo.typ")
        demo.write_text('#set page(paper: "a4", margin: 0pt)\n'
                        '#place(top + left, dx: 5mm, image("form.pdf", width: 200mm))', encoding="utf-8")
        subprocess.run(["typst", "compile", str(demo)], check=True, timeout=30)
        append_form(self.doc, demo.with_suffix(".pdf"), 0)
        self.doc.save(self.path)
        self.assertEqual(self.doc.paragraphs[-1].text, "Study")
        self.assertAlmostEqual(self.doc.inline_shapes[0].width.pt, 55.35 * 200 / 210, places=1)
        with ZipFile(self.path) as archive:
            media, = [name for name in archive.namelist() if name.startswith("word/media/")]
            with Image.open(BytesIO(archive.read(media))) as image:
                self.assertEqual(image.mode, "RGBA")
                self.assertEqual(image.size, (120, 80))
                self.assertEqual(image.getpixel((0, 0))[3], 0)
                self.assertEqual(image.getpixel((30, 40)), (40, 140, 200, 255))
                self.assertEqual(image.getpixel((70, 40)), (100, 150, 240, 128))

    def test_rejects_rotated_reflected_skewed_and_stretched_forms(self):
        for matrix in (b"0 1 -1 0 595 0", b"-1 0 0 1 595 0", b"1 0 .1 1 0 0", b".9 0 0 1 0 0"):
            with self.subTest(matrix=matrix):
                _form(self.pdf, wrappers=(matrix,))
                with self.assertRaisesRegex(ValueError, "пропорциональный масштаб"):
                    append_form(self.doc, self.pdf, 0)
                self.assertEqual(self.doc.paragraphs, [])

    def test_unusable_sheets_are_not_rendered_as_page_backgrounds(self):
        for option in ("blank", "full_image", "rotate"):
            with self.subTest(option=option):
                _form(self.pdf, **{option: True})
                with self.assertRaises(ValueError):
                    append_form(self.doc, self.pdf, 0)
                self.assertEqual(self.doc.paragraphs, [])
