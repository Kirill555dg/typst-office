"""Nonbreaking spaces are source semantics, never inferred from digits or distances."""
from pathlib import Path
import shutil
import subprocess
from tempfile import TemporaryDirectory
import unittest

from docx import Document

from typst_office.build import build
from typst_office.native_tags import Piece, text_runs


class Spacing(unittest.TestCase):
    def test_explicit_spaces_replace_synthetic_spaces_only(self):
        def piece(value, lang=None):
            return Piece(0, (1, 0, 3, 10), value, lang)

        spans = [piece("Скорость 1 "), piece("\xa0"), piece(" Gbit", "en"),
                 piece(" за пере"), piece("\x02"), piece("ход")]
        self.assertEqual(list(text_runs(spans, soft_hyphens=True)),
                         [("Скорость 1\xa0", None), ("Gbit", "en"), (" за пере\xadход", None)])
        geometric = [piece("1"), Piece(0, (12, 0, 13, 10), "Гбит")]
        self.assertEqual(list(text_runs(geometric)), [("1 Гбит", None)])

    @unittest.skipUnless(shutil.which("typst"), "Requires typst compiler")
    def test_editable_runs_and_link_boundaries(self):
        installed = subprocess.check_output(["typst", "fonts"], text=True).splitlines()
        for font in ["Libertinus Serif", "Times New Roman", "Liberation Serif"]:
            if font not in installed:
                continue
            with self.subTest(font=font), TemporaryDirectory() as tmp:
                src = Path(tmp) / "spaces.typ"
                src.write_text(
                    f'#set text(lang:"ru", font:"{font}")\n'
                    'Рассмотрим 7~примеров. Для передачи используем канал 1~Гбит/с.\n\n'
                    'Рассмотрим 7 примеров. Для передачи используем канал 1 Гбит/с.\n\n'
                    'См.~#link("https://example.org/a")[материал]~1.\n\n'
                    '#link("https://example.org/b")[Первый~раз]~#link("https://example.org/c")[Второй].\n\n'
                    '#link("https://example.org/b")[Первый] #link("https://example.org/c")[Второй].',
                    encoding="utf-8")
                dest = Path(tmp) / "out"
                build(src, "docx", dest, engine="none")
                ps = Document(dest / "export.docx").paragraphs
                self.assertEqual(ps[0].text, "Рассмотрим 7\xa0примеров. Для передачи используем канал 1\xa0Гбит/с.")
                self.assertEqual(ps[1].text, ps[0].text.replace("\xa0", " "))
                self.assertEqual(ps[2].text, "См.\xa0материал\xa01.")
                self.assertEqual(ps[3].text, "Первый\xa0раз\xa0Второй.")
                self.assertEqual([link.text for link in ps[3].hyperlinks], ["Первый\xa0раз", "Второй"])
                self.assertEqual(ps[4].text, "Первый Второй.")

    @unittest.skipUnless(shutil.which("typst"), "Requires typst compiler")
    def test_nonbreaking_glyph_before_ordinary_spaces(self):
        # A shared glyph may be mapped to NBSP first. /ActualText for ordinary
        # spaces must still win when the same character code recurs later.
        with TemporaryDirectory() as tmp:
            src = Path(tmp) / "first.typ"
            installed = subprocess.check_output(["typst", "fonts"], text=True).splitlines()
            font = next(f for f in ("Times New Roman", "Liberation Serif", "Libertinus Serif") if f in installed)
            src.write_text(
                f'#set text(lang:"ru", font:"{font}")\n'
                '1~Гбит/с и 1 Гбит/с.', encoding="utf-8")
            dest = Path(tmp) / "out"
            build(src, "docx", dest, engine="none")
            self.assertEqual(Document(dest / "export.docx").paragraphs[0].text, "1\xa0Гбит/с и 1 Гбит/с.")
