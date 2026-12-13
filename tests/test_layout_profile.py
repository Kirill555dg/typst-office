"""Integration boundaries between native Word layout and the external renderer."""
from contextlib import redirect_stderr, redirect_stdout
from io import StringIO
import json
from pathlib import Path
import shutil
import tempfile
import unittest
from unittest.mock import patch

from docx import Document
from docx.shared import Pt
from pypdf import PdfWriter

from typst_office.build import build
from typst_office.cli import main
from typst_office.word_check import check_docx
from typst_office.word_layout import BODY_STEP, CAPTION_GAP, TABLE_GAP
from typst_office.word_native import _check_cell_positions
from typst_office.native_tags import Node, Piece

EXAMPLES = Path(__file__).resolve().parents[1] / "examples"


class NativeLayout(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.dest = Path(tmp.name) / "output"

    def test_bad_source_cannot_pass_by_comparing_to_its_own_damaged_copy(self):
        def row(y, page=0):
            return [Node("TD", [Piece(page, (10, y, 35, y+10), "A")])], False, {}
        _check_cell_positions([row(10), row(10, 1)], "Таблица 1")
        with self.assertRaisesRegex(ValueError, "Таблица 1, строка 2"):
            _check_cell_positions([row(10), row(10)], "Таблица 1")

    def test_restore_requires_engine_before_compilation(self):
        with patch("typst_office.build.compile_typst") as compile_source:
            with self.assertRaisesRegex(ValueError, "--engine none"):
                build(EXAMPLES / "record.typ", "docx", self.dest, engine="none", restore_metadata=True)
            compile_source.assert_not_called()
        self.assertFalse(self.dest.exists())

    @unittest.skipUnless(shutil.which("typst"), "Requires typst compiler")
    def test_spacing_and_equation_regression(self):
        build(EXAMPLES / "record.typ", "docx", self.dest, engine="none")
        path = self.dest / "export.docx"
        doc = Document(path)
        self.assertEqual(doc.styles["Normal"].paragraph_format.line_spacing, 1.5)
        self.assertEqual(doc.styles["Heading 1"].paragraph_format.space_after.pt, 0)
        self.assertEqual(doc.styles["GOSTCaption"].paragraph_format.line_spacing, 1)
        equation = doc.styles["GOSTEquation"].paragraph_format
        self.assertAlmostEqual(equation.space_after.pt, BODY_STEP, places=2)
        self.assertAlmostEqual(equation.space_before.pt, BODY_STEP, places=2)
        self.assertFalse(check_docx(path, title_page=False)["errors"])
        equation.space_after = Pt(0)
        doc.save(path)
        self.assertIn("свободную строку", str(check_docx(path, title_page=False)["errors"]))

    @unittest.skipUnless(shutil.which("typst"), "Requires typst compiler")
    def test_grid_ratios_values_and_post_table_gap(self):
        report = build(EXAMPLES / "table.typ", "docx", self.dest, engine="none")
        self.assertTrue(any("разрывы" in w for w in report["structure"]["warnings"]))
        self.assertFalse(report["errors"])
        doc = Document(self.dest / "export.docx")
        grid = doc.tables[0]
        self.assertEqual([round(c.width.mm, 1) for c in grid.columns], [41.3, 82.5, 41.3])
        self.assertEqual(len(grid.rows), 49)
        for i, row in enumerate(grid.rows[1:]):
            self.assertEqual([c.text.strip() for c in row.cells],
                             [str(i//2+1), ("Первое", "Второе")[i%2], str(i+2)])
        self.assertAlmostEqual(doc.paragraphs[-1].paragraph_format.space_before.pt, TABLE_GAP, places=2)

    @unittest.skipUnless(shutil.which("typst"), "Requires typst compiler")
    def test_verified_cuts_use_earlier_editor_and_recheck(self):
        def fake(office, engine):
            path = office.with_name(engine + ".pdf")
            shutil.copyfile(office.with_name("reference.pdf"), path)
            return path, engine

        def analyze(docx, pdf):
            cut = 30 if pdf.stem == "libreoffice" else 32
            split = len(Document(docx).tables) == 2
            return {"tables": 1, "breaks": {} if split else {"1": [cut]},
                    "errors": [] if split else ["Нет подписи."], "warnings": []}

        for auto in (True, False):
            with (patch("typst_office.build.render", side_effect=fake),
                  patch("typst_office.build._proof", return_value={}),
                  patch("typst_office.content_check.check_render", side_effect=lambda *a, **k: {"errors": []}),
                  patch("typst_office.table_pages.analyze_tables", side_effect=analyze) as check):
                folder = self.dest / str(auto)
                report = build(EXAMPLES / "table.typ", "docx", folder, engine="both", auto_table_breaks=auto)
                self.assertEqual(len(report["errors"]), 0 if auto else 2)
                self.assertEqual(report["pagination"]["automatic"], {"1": [30]} if auto else {})
                self.assertEqual(check.call_count, 4 if auto else 2)
                doc = Document(folder / "export.docx")
                if auto:
                    self.assertEqual([len(t.rows) for t in doc.tables], [31, 19])
                    self.assertIn("Продолжение таблицы 1", [p.text for p in doc.paragraphs])
                    self.assertEqual(doc.tables[1].cell(0, 0).text, "Серия")

    def test_roundtrip_metadata_does_not_change_visual_acceptance(self):
        def blank(path, title=None):
            writer = PdfWriter()
            writer.add_blank_page(220, 180)
            if title:
                writer.add_metadata({"/Title": title})
            writer.write(path)

        def fake(office, binary):
            raw = office.with_name("libreoffice.pdf")
            blank(raw)
            return raw

        source = self.dest.with_name("in.pdf")
        blank(source, "Проверка")
        for fail in (True, False):
            dest = self.dest / str(fail)
            with (patch("typst_office.roundtrip.executable", return_value="libreoffice"),
                  patch("typst_office.roundtrip.sp.check_output", return_value="test"),
                  patch("typst_office.roundtrip._render", side_effect=fake),
                  patch("typst_office.pdf_metadata.verify_integrity",
                        side_effect=ValueError("private") if fail else None, return_value={"dpi": 144}),
                  redirect_stderr(StringIO()), redirect_stdout(StringIO())):
                status = main(["roundtrip", str(source), "odt", str(dest), "--restore-metadata"])
            report = json.loads((dest / "roundtrip.json").read_text())
            self.assertTrue(report["accepted"])
            self.assertTrue((dest / "libreoffice.pdf").exists())
            self.assertEqual((dest / "libreoffice.metadata.pdf").exists(), not fail)
            self.assertEqual(status, int(fail))
            self.assertNotIn("private", str(report))

    def test_caption_roles_after_code_or_before_table(self):
        from typst_office.word_layout import create
        from docx.enum.text import WD_ALIGN_PARAGRAPH

        doc = create(False)
        doc.add_paragraph("Абзац")
        doc.add_paragraph("x = 1", "GOSTCode")
        title = doc.add_paragraph("Таблица 1 — Данные", "GOSTCaption")
        title.paragraph_format.keep_with_next = True
        doc.add_table(rows=1, cols=1)
        doc.add_paragraph("x = 2", "GOSTCode")
        cap = doc.add_paragraph("Рисунок 2 — Пример", "GOSTCaption")
        cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cap.paragraph_format.space_after = Pt(CAPTION_GAP)
        doc.add_table(rows=1, cols=1)
        path = self.dest.with_suffix(".docx")
        doc.save(path)
        self.assertEqual(check_docx(path, title_page=False)["errors"], [])
        cap.paragraph_format.space_after = Pt(0)
        doc.save(path)
        self.assertIn("после подписи", str(check_docx(path, title_page=False)["errors"]))

    def test_markup_cannot_reset_page_number_after_forms(self):
        from typst_office.word_forms import finish_forms
        from typst_office.word_layout import create, element

        doc = create(True)
        for i in range(3):
            p = doc.add_paragraph(f"Бланк {i + 1}", "GOSTForm")
            p.paragraph_format.page_break_before = bool(i)
        finish_forms(doc, 3)
        doc.add_heading("Введение", 1)
        doc.add_paragraph("Текст работы.")
        path = self.dest.with_suffix(".docx")
        doc.save(path)
        result = check_docx(path)
        self.assertEqual(result["errors"], [])
        self.assertEqual(result["stats"]["first_numbered_page"], 4)
        doc.sections[-1]._sectPr.append(element("pgNumType", start=1))
        doc.save(path)
        self.assertIn("сквозная", str(check_docx(path)["errors"]))

    @unittest.skipUnless(shutil.which("typst"), "Requires typst compiler")
    def test_slide_background_is_reported_in_json(self):
        src = self.dest.with_name("formula.typ")
        src.write_text('= Result\nA formula $x^2$ with text.', encoding="utf-8")
        result = build(src, "pptx", self.dest, engine="none")
        item, = result["structure"]["background"]
        self.assertEqual(item["page"], 1)
        self.assertGreater(item["on_background"], 0)
        self.assertGreater(item["editable_lines"], 0)
