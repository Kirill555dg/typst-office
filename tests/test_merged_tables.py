"""Merged cells must remain editable and occur only once in the physical table."""
from pathlib import Path
import shutil
import tempfile
import unittest

from docx import Document

from typst_office.build import build
from typst_office.content_check import _check_data_rows
from typst_office.native_tags import Node
from typst_office.word_native import _table_rows


TABLE = """#figure(
  table(columns: 3, table.header([Group], [Item], [Type]),
    table.cell(rowspan: 2)[Alpha], [X], table.cell(rowspan: 2)[One],
    [Y],
    [Beta], table.cell(rowspan: 2)[Z], [Two],
    [Gamma], [Three],
  ), caption: [Groups],
)"""


@unittest.skipUnless(shutil.which("typst"), "Requires typst compiler")
class MergedTables(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.output = self.root / "build"
        self.path = self.output / "export.docx"

    def compile(self, source, lang="en", breaks=None):
        src = self.root / "example.typ"
        src.write_text(f'#set text(lang: "{lang}")\n= Grouping\nTest paragraph.\n' + source,
                       encoding="utf-8")
        result = build(src, "docx", self.output, engine="none", breaks=breaks)
        self.assertEqual(result["errors"], [])
        return Document(self.path)

    def test_adjacent_and_staggered_merges(self):
        doc = self.compile(TABLE)
        t = doc.tables[0]
        self.assertEqual([[tc.vMerge for tc in row._tr.tc_lst] for row in t.rows], [
            [None]*3,
            ["restart", None, "restart"], ["continue", None, "continue"],
            [None, "restart", None], [None, "continue", None],
        ])
        self.assertEqual(t.cell(2, 1).text, "Y")
        self.assertEqual(t.cell(4, 2).text, "Three")
        self.assertEqual(len(t._tbl.xpath('.//w:t[text()="Alpha"]')), 1)
        t.cell(2, 0).text = "Changed"
        doc.save(self.path)
        self.assertEqual(Document(self.path).tables[0].cell(1, 0).text, "Changed")

    def test_physical_row_check(self):
        doc = self.compile(TABLE)
        text = "AlphaXOneYBetaZTwoGammaThree"
        stats, errors, warnings = {}, [], []
        _check_data_rows(self.path, text, stats, errors, warnings)
        self.assertEqual((stats["data_rows"], errors, warnings), (4, [], []))
        _check_data_rows(self.path, text.replace("Y", ""), {}, errors, [])
        self.assertIn("строка 3", errors[0])
        doc.tables[0].rows[1]._tr.tc_lst[0].vMerge = None
        doc.save(self.path)
        errors.clear()
        _check_data_rows(self.path, text, {}, errors, [])
        self.assertIn("строка 3, столбец 1", errors[0])

    def test_fully_covered_row_is_not_a_header(self):
        doc = self.compile("#table(columns: 2, table.cell(rowspan: 2)[A], table.cell(rowspan: 2)[B], [C], [D])")
        row = doc.tables[0].rows[1]
        self.assertFalse(row._tr.xpath(".//w:tblHeader"))
        self.assertEqual([c.text for c in row.cells], ["A", "B"])

    def test_break_between_groups_repeats_header(self):
        doc = self.compile(TABLE, "ru", {"1": [2]})
        self.assertEqual(len(doc.tables), 2)
        self.assertEqual(doc.tables[1].cell(0, 0).text, "Group")
        self.assertEqual(doc.tables[1].cell(2, 1).text, "Z")

    def test_break_through_group_is_rejected(self):
        with self.assertRaisesRegex(ValueError, "Таблица 1, с. 1.*пересекает объединение"):
            self.compile(TABLE, "ru", {"1": [1]})
        self.assertFalse(self.output.exists())

    def test_bad_table_names_page_and_number(self):
        invalid = "#table(columns: 2, table.cell(colspan: 2)[AB], [C], [D])"
        with self.assertRaisesRegex(ValueError, "Таблица 2, с. 2, строка 1.*столбцов"):
            self.compile(TABLE + "\n#pagebreak()\n" + invalid)
        self.assertFalse(self.output.exists())


class GridChecks(unittest.TestCase):
    def test_invalid_span_and_misaligned_rows(self):
        one, two = Node("TD"), Node("TD", attrs={"/RowSpan": 2})
        for rows in ([[two]], [[one, one], [one]], [[two], [one]], [[Node("TH", attrs={"/RowSpan": 2})], []]):
            with self.subTest(rows=rows), self.assertRaisesRegex(ValueError, "Таблица 8, с. 4"):
                list(_table_rows([Node("TR", row) for row in rows], "Таблица 8, с. 4"))
