"""Language boundaries must not change the report text or its hyperlinks."""
from pathlib import Path
import shutil
import subprocess
from tempfile import TemporaryDirectory
import unittest

from docx import Document

from typst_office.native_tags import Piece, combine, text_runs
from typst_office.word_native import _Report


class WordLanguage(unittest.TestCase):
    def test_adjacent_spans_keep_spaces_and_discretionary_hyphens(self):
        def piece(value, lang=None, page=0):
            return Piece(page, (10, 10, 30, 20), value, lang)

        spans = [piece("Итог "), piece(" green", "en-GB"), piece(" tea ", "en-GB"),
                 piece(" для пере"), piece("\x02"), piece("носа", page=1), piece(".", page=1)]
        self.assertEqual(list(text_runs(spans)), [
            ("Итог ", None), ("green tea ", "en-GB"), ("для переноса.", None)])
        self.assertEqual(combine(spans), "Итог green tea для переноса.")
        self.assertEqual(list(text_runs([piece("Раз"), piece("ряд")])), [("Разряд", None)])

    @unittest.skipUnless(shutil.which("typst"), "Requires typst compiler")
    def test_language_in_heading_paragraph_and_hyperlink(self):
        with TemporaryDirectory() as tmp:
            src = Path(tmp) / "mixed.typ"
            src.write_text(
                '#set text(lang: "ru", region: "RU")\n'
                '= Наш #text(lang: "en", region: "GB")[example]\n'
                'Пример #text(lang: "en", region: "GB")[green tea] для '
                '#link("https://example.org")[сайта #text(lang: "en", region: "GB")[example]]. '
                'Второе предложение.\n\n'
                '#set text(lang: "fr", region: "FR")\nLe petit prince.', encoding="utf-8")
            subprocess.run(["typst", "compile", str(src)], check=True, timeout=30)
            report = _Report(src.with_suffix(".pdf"), [], 0, None)
            dest = src.with_suffix(".docx")
            report.save(dest)
            heading, paragraph, french = Document(dest).paragraphs

        self.assertEqual(french.text, "Le petit prince.")
        self.assertEqual(french._p.xpath("./w:r/w:rPr/w:lang/@w:val"), ["fr-FR"])
        self.assertEqual(heading.text, "Наш example")
        self.assertEqual(paragraph.text, "Пример green tea для сайта example. Второе предложение.")
        self.assertEqual([link.address for link in paragraph.hyperlinks], ["https://example.org"])
        self.assertEqual(paragraph.hyperlinks[0].text, "сайта example")
        for p, expected in ((heading, ["example"]), (paragraph, ["green tea", "example"])):
            texts = p._p.xpath('.//w:r[w:rPr/w:lang[@w:val="en-GB"]]/w:t/text()')
            self.assertEqual([t.strip() for t in texts], expected)
