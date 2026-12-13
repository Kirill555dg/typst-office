"""Preserve PDF link destinations in editable references and ordinary list items."""
from pathlib import Path
import shutil
import subprocess
from tempfile import TemporaryDirectory
import unittest

from docx import Document

from typst_office.word_native import _Report


@unittest.skipUnless(shutil.which("typst"), "Requires typst compiler")
class Bibliography(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)

    def convert(self, body):
        source = self.root / "example.typ"
        source.write_text(
            '#set page(paper: "a4", margin: 30mm)\n'
            '#set text(lang: "ru", size: 14pt)\n'
            '= Обзор\n' + body, encoding="utf-8")
        subprocess.run(["typst", "compile", str(source)], check=True, timeout=30)
        report = _Report(source.with_suffix(".pdf"), [], 0, None)
        docx = source.with_suffix(".docx")
        report.save(docx)
        self.assertFalse(any("только в PDF" in w for w in report.warnings))
        return report, Document(docx).paragraphs

    def sources(self, style):
        ids = [f"source{i:02}" for i in range(1, 21)]
        (self.root / "sources.yml").write_text("".join(
            f"{key}:\n  type: web\n  title: Исследование {key} о выборе методов проверки данных\n"
            f"  url: https://example.org/reports/{key}\n"
            for key in ids), encoding="utf-8")
        return self.convert(
            " ".join(f"См. @{key}." for key in ids) + "\n\nПовторно @source03.\n"
            '#pagebreak()\n'
            f'#bibliography("sources.yml", style: "{style}")\n')

    def test_links_across_pages(self):
        report, paragraphs = self.sources("ieee")
        entries = [p for p in paragraphs if p.style.name == "GOSTReference"]
        pages = {item.page for item in report.source.blocks[-1].walk("LI")}
        self.assertGreaterEqual(len(pages), 2)
        self.assertEqual(len(entries), 20)
        citations = paragraphs[1].hyperlinks
        self.assertEqual(len(citations), len(entries))
        self.assertEqual(len({h.fragment for h in citations}), len(entries))
        self.assertEqual(paragraphs[2].hyperlinks[0].fragment, citations[2].fragment)
        for i, (entry, citation) in enumerate(zip(entries, citations), 1):
            self.assertIn(citation.fragment, entry._p.xpath("./w:bookmarkStart/@w:name"))
            back, web = entry.hyperlinks
            self.assertEqual(web.address, f"https://example.org/reports/source{i:02}")
            self.assertEqual(web.text, web.address)
            self.assertEqual(back.text, f"[{i}]")
            self.assertEqual([back.fragment], citation._hyperlink.xpath(
                "preceding-sibling::*[1][self::w:bookmarkStart]/@w:name"))

    def test_author_date_has_no_extra_labels(self):
        _, paragraphs = self.sources("apa")
        entries = [p for p in paragraphs if p.style.name == "GOSTReference"]
        self.assertEqual(len(entries), 20)
        for i, entry in enumerate(entries, 1):
            self.assertTrue(entry.text.startswith(f"Исследование source{i:02}"))
            self.assertEqual([link.address for link in entry.hyperlinks],
                             [f"https://example.org/reports/source{i:02}"])

    def test_nested_lists_keep_text_and_links_once(self):
        _, paragraphs = self.convert(
            '+ Первый #link("https://example.org/a")[ссылка]\n'
            '  + Вложенный #link("https://example.org/b")[вторая]\n'
            '+ Второй элемент\n')
        items = [p for p in paragraphs if p.style.name == "GOSTList"]
        self.assertEqual([p.text for p in items],
                         ["1. Первый ссылка", "1. Вложенный вторая", "2. Второй элемент"])
        self.assertEqual([h.address for p in items for h in p.hyperlinks],
                         ["https://example.org/a", "https://example.org/b"])
