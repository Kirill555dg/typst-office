from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from docx.shared import Pt
from pptx import Presentation
from pptx.util import Pt as PptPt
from typst_office.word_layout import create
from typst_office.word_check import check_docx
from typst_office.content_check import _check_data_rows, check_slides
from test_content_check import _write


class Structure(unittest.TestCase):
    def test_slide_text_and_slide_number(self):
        with TemporaryDirectory() as d:
            src, pdf = Path(d)/"slides.pptx", Path(d)/"out.pdf"
            deck = Presentation()
            deck.slide_width, deck.slide_height = PptPt(595.276), PptPt(841.89)
            for word in ("PageOne", "PageTwo"):
                slide = deck.slides.add_slide(deck.slide_layouts[6])
                slide.shapes.add_textbox(0, 0, 2000000, 2000000).text = word
            deck.save(src)
            _write(pdf, [[(90, 735, "PageOne")], [(90, 735, "PageTwo")]])
            self.assertFalse(check_slides(src, pdf)["errors"])
            _write(pdf, [[(90, 735, "PageTwo")], [(90, 735, "PageOne")]])
            self.assertEqual(check_slides(src, pdf)["stats"]["missing"], 2)

    def test_table_font_and_row_order(self):
        with TemporaryDirectory() as d:
            src = Path(d)/"text.docx"
            doc = create(False)
            doc.add_paragraph("Example")
            t = doc.add_table(rows=2, cols=2)
            for i, val in enumerate(("One", "2", "Two", "3")):
                p = t.cell(*divmod(i, 2)).paragraphs[0]
                p.style = "GOSTCell"
                p.add_run(val)
            doc.save(src)
            self.assertFalse(check_docx(src, title_page=False)["errors"])
            for text, fail in (("One2Two3", False), ("One2Two4", True), ("Two3One2", True)):
                errors = []
                _check_data_rows(src, text, {}, errors, [])
                self.assertEqual(bool(errors), fail)
            p.runs[0].font.size = Pt(8)
            doc.save(src)
            self.assertTrue(any("12 пт" in item for item in check_docx(src, title_page=False)["errors"]))
