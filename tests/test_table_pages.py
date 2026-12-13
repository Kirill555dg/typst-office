"""Paginate the editable Word grid against a separately rendered, synthetic PDF."""
import json
from pathlib import Path
import shutil
import subprocess
from tempfile import TemporaryDirectory
import unittest

from docx.shared import Mm
from docx.oxml import OxmlElement

from typst_office.content_check import check_render
from typst_office.table_pages import analyze_tables
from typst_office.word_layout import create


CAPTION = "Таблица А.1 — Результаты"
CONTINUE = "Продолжение таблицы А.1"
HEADER = ("Код", "Показатель")


def grid(*rows):
    cells = ", ".join(f"[{s}]" for row in rows for s in row)
    return f"#grid(columns: (82.5mm, 82.5mm), {cells})"


def part(caption, *rows):
    return caption + "\n\n" + grid(HEADER, *rows)


@unittest.skipUnless(shutil.which("typst"), "Requires typst compiler")
class Pagination(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.doc = create(False)

    def table(self, *rows, caption=CAPTION):
        self.doc.add_paragraph(caption, "GOSTCaption")
        table = self.doc.add_table(rows=0, cols=2)
        for column in table.columns:
            column.width = Mm(82.5)
        for index, values in enumerate((HEADER, *rows)):
            row = table.add_row()
            if index == 0:
                row._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
            for cell, value in zip(row.cells, values):
                cell.text = value
                cell.paragraphs[0].style = "GOSTCell"
        return table

    def audit(self, *pages):
        docx = self.root / "sample.docx"
        self.doc.save(docx)
        src = self.root / "sample.typ"
        src.write_text(
            "#set page(paper: \"a4\", margin: (left: 30mm, right: 15mm, y: 20mm))\n"
            "#set text(lang: \"ru\")\n" + "\n#pagebreak()\n".join(pages), encoding="utf-8")
        subprocess.run(["typst", "compile", str(src)], check=True, timeout=30)
        return analyze_tables(docx, src.with_suffix(".pdf"))

    def test_existing_break_and_additional_break_are_distinct(self):
        rows = [(str(i), "Значение") for i in range(1, 8)]
        self.doc.add_table(rows=1, cols=1)  # unrelated layout table
        self.table(*rows[:2])
        self.table(*rows[2:], caption=CONTINUE)
        report = self.audit(part(CAPTION, *rows[:2]), part(CONTINUE, *rows[2:4]),
                            grid(HEADER, *rows[4:6]), grid(HEADER, *rows[6:]))
        self.assertEqual(report["tables"], 1)
        self.assertEqual(report["breaks"], {"А.1": [4, 6]})
        self.assertEqual(len(report["errors"]), 2)
        self.assertFalse(report["warnings"])
        fixed = self.audit(part(CAPTION, *rows[:2]), part(CONTINUE, *rows[2:]))
        self.assertEqual(fixed, {"errors": [], "warnings": [], "breaks": {}, "tables": 1,
                                 "column_matches": [2, 3]})

    def test_short_wrapped_cells_use_verified_columns_only(self):
        self.doc.add_table(rows=1, cols=1)
        self.table(("Часть первая", "Порядок важен"))
        docx, pdf = self.root / "sample.docx", self.root / "sample.pdf"
        report = self.audit(part(CAPTION, ("Часть", "Порядок"), ("первая", "важен")))
        self.assertEqual(report["column_matches"], [2])
        self.assertEqual(json.loads(json.dumps(report)), report)
        self.assertTrue(check_render(docx, pdf, first_number=2)["errors"])
        checked = check_render(docx, pdf, first_number=2, tables=report)
        self.assertEqual(checked["errors"], [])
        self.assertEqual(checked["stats"]["data_rows"], 1)
        changed = self.audit(part(CAPTION, ("Часть", "Порядок"), ("другая", "важен")))
        self.assertFalse(changed["column_matches"])
        self.assertTrue(check_render(docx, pdf, first_number=2, tables=changed)["errors"])

    def test_continuation_label_must_match_whole_number(self):
        for short, long in (("1", "10"), ("1.1", "1.10")):
            with self.subTest(short=short):
                self.doc = create(False)
                pages = []
                for label in (short, long):
                    cap, cont = "Таблица " + label + " — Данные", "Продолжение таблицы " + label
                    self.table(("1", "А"), caption=cap)
                    pages.append(part(cap, ("1", "А")))
                    self.table(("2", "Б"), ("3", "В"), caption=cont)
                    if label == short:
                        pages.extend([part(cont, ("2", "Б")), grid(HEADER, ("3", "В"))])
                    else:
                        pages.append(part(cont, ("2", "Б"), ("3", "В")))
                report = self.audit(*pages)
                self.assertEqual(report["breaks"], {short: [2]})
                self.assertEqual(len(report["errors"]), 1)
                self.assertFalse(report["warnings"])

    def test_numeric_header_belongs_to_next_line(self):
        pages = []
        for label in ("1", "10"):
            for title in ("Таблица " + label + " — Данные", "Продолжение таблицы " + label):
                table = self.table(("А", "Б"), caption=title)
                table.cell(0, 0).text = "0"
                pages.append(title + "\n\n" + grid(("0", "Показатель"), ("А", "Б")))
        report = self.audit(*pages)
        self.assertEqual(report["column_matches"], [1, 2, 3, 4])
        self.assertFalse(report["warnings"])

    def test_flat_match_is_not_column_evidence(self):
        self.table(("А", "Б"))
        report = self.audit(CAPTION + "\n\nКод Показатель\n\nА Б")
        self.assertFalse(report["column_matches"])

    def test_interleaved_wrapped_cell_text(self):
        self.table(("Часть первая", "Порядок важен"), ("Часть вторая", "Проверка"))
        report = self.audit(part(CAPTION, ("Часть", "Порядок"), ("первая", "важен")),
                            grid(HEADER, ("Часть вторая", "Проверка")))
        self.assertEqual(report["breaks"], {"А.1": [1]})
        self.assertTrue(report["errors"])

    def test_merge_chain_moves_together(self):
        rows = [("1", "А"), ("2", "Б"), ("", "В"), ("4", ""), ("5", "Д")]
        table = self.table(*rows)
        table.cell(2, 0).merge(table.cell(3, 0))
        table.cell(3, 1).merge(table.cell(4, 1))
        report = self.audit(part(CAPTION, *rows[:3]), grid(HEADER, *rows[3:]))
        self.assertEqual(report["breaks"], {"А.1": [1]})
        self.assertTrue(report["errors"])

    def test_cannot_split_merged_first_group(self):
        rows = [("X", "А"), ("", "Б"), ("Y", "В")]
        table = self.table(*rows)
        table.cell(1, 0).merge(table.cell(2, 0))
        report = self.audit(part(CAPTION, *rows[:1]), grid(HEADER, *rows[1:]))
        self.assertFalse(report["breaks"])
        self.assertTrue(report["errors"])

    def test_vertical_centre_of_merge_may_land_on_next_page(self):
        rows = [("1", "А"), ("Группа", "Б"), ("", "В"), ("4", "Г")]
        table = self.table(*rows)
        table.cell(2, 0).merge(table.cell(3, 0))
        report = self.audit(part(CAPTION, rows[0], ("", "Б")), grid(HEADER, ("Группа", "В"), rows[3]))
        self.assertEqual(report["breaks"], {"А.1": [1]})

    def test_physically_split_row_moves_whole(self):
        self.table(("А", "Первая"), ("Б", "Вторая строка"), ("В", "Последняя"))
        report = self.audit(part(CAPTION, ("А", "Первая"), ("Б", "Вторая")),
                            grid(HEADER, ("", "строка"), ("В", "Последняя")))
        self.assertEqual(report["breaks"], {"А.1": [1]})

    def test_break_in_unrepeated_header_table(self):
        self.table(("А", "Первая"), ("Б", "Вторая"))
        report = self.audit(part(CAPTION, ("А", "Первая")), grid(("Б", "Вторая")))
        self.assertEqual(report["breaks"], {"А.1": [1]})

    def test_multiple_continuations_keep_absolute_row_numbers(self):
        rows = [(str(i), "Значение") for i in range(1, 8)]
        self.table(*rows[:2])
        self.table(*rows[2:4], caption=CONTINUE)
        self.table(*rows[4:], caption=CONTINUE)
        report = self.audit(part(CAPTION, *rows[:2]), part(CONTINUE, *rows[2:4]),
                            part(CONTINUE, *rows[4:5]), grid(HEADER, *rows[5:]))
        self.assertEqual(report["breaks"], {"А.1": [5]})

    def test_no_guess_for_unlocatable_rows_or_duplicate_caption(self):
        rows = [("A", "B"), ("C", "D")]
        self.table(*rows)
        for contents in (part(CAPTION, *rows[:1]), part(CAPTION, *rows) + "\n\n" + CAPTION):
            with self.subTest(contents=contents):
                report = self.audit(contents)
                self.assertFalse(report["breaks"])
                self.assertTrue(report["warnings"])

    def test_no_spurious_break_for_identical_rows_on_one_page(self):
        rows = [("1", "А")] * 5
        self.table(*rows)
        report = self.audit(part(CAPTION, *rows))
        self.assertFalse(report["breaks"])
        self.assertFalse(report["errors"])

    def test_orphan_caption_does_not_propose_row_zero(self):
        rows = [("1", "А"), ("2", "Б")]
        self.table(*rows)
        report = self.audit(CAPTION, grid(HEADER, *rows))
        self.assertTrue(report["errors"])
        self.assertFalse(report["breaks"])

    def test_unobservable_blank_row_does_not_change_boundary(self):
        rows = [("1", "А"), ("", ""), ("2", "Б")]
        self.table(*rows)
        report = self.audit(part(CAPTION, rows[0]), grid(HEADER, *rows[1:]))
        self.assertTrue(report["warnings"])
        self.assertFalse(report["breaks"])
