"""Printed page numbers belong to the editor PDF, not the field cache in Word."""
from pathlib import Path
import shutil
import subprocess
from tempfile import TemporaryDirectory
import unittest

from typst_office.outline_check import check_outline
from typst_office.word_layout import create, element, field


@unittest.skipUnless(shutil.which("typst"), "Requires typst compiler")
class Outline(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.doc = create(False)

    def entry(self, label, target):
        p = self.doc.add_paragraph(label, "GOSTOutline")
        p.add_run("\t")
        field(p, f"PAGEREF part{target} \\h", "2")

    def heading(self, label, target):
        p = self.doc.add_paragraph(label, "GOSTSection")
        p._p.insert(1, element("bookmarkStart", id=target, name=f"part{target}"))
        p._p.append(element("bookmarkEnd", id=target))

    def audit(self, *pages):
        docx = self.root / "sample.docx"
        self.doc.save(docx)
        src = self.root / "sample.typ"
        src.write_text('#set text(lang: "ru")\n' + '\n#pagebreak()\n'.join(pages), encoding="utf-8")
        subprocess.run(["typst", "compile", str(src)], check=True, timeout=30)
        return check_outline(docx, src.with_suffix(".pdf"))

    def test_repagination_and_wrapped_labels(self):
        self.entry("Приложение А (справочное) Данные", 12)
        self.heading("ПРИЛОЖЕНИЕ А\nДанные", 12)
        result = self.audit("Приложение А (справочное)\n\nДанные ...... 3", "Абзац", "ПРИЛОЖЕНИЕ А\n\nДанные")
        self.assertEqual(result, {"checked": 1, "errors": [], "warnings": []})

    def test_incorrect_printed_number_is_reported_without_private_text(self):
        self.entry("Личные сведения", 14)
        self.heading("СЕКРЕТ", 14)
        result = self.audit("Личные сведения ... 2", "Абзац", "СЕКРЕТ")
        self.assertEqual(result["checked"], 1)
        self.assertEqual(len(result["errors"]), 1)
        self.assertIn("2", str(result))
        self.assertIn("3", str(result))
        self.assertNotIn("Личные", str(result))
        self.assertNotIn("СЕКРЕТ", str(result))

    def test_ambiguous_heading_or_number(self):
        self.entry("Раздел", 10)
        self.heading("РАЗДЕЛ", 10)
        for pages in (("Раздел ... 2", "РАЗДЕЛ", "РАЗДЕЛ"), ("Раздел ... 4\n\nРаздел ... 2", "РАЗДЕЛ"),
                      ("Раздел ... ?", "РАЗДЕЛ"), ("Раздел ... 2", "Нет заголовка")):
            with self.subTest(pages=pages):
                result = self.audit(*pages)
                self.assertEqual(result["checked"], 0)
                self.assertFalse(result["errors"])
                self.assertTrue(result["warnings"])

    def test_equal_titles_resolved_by_order_and_pageref(self):
        self.entry("Первая", 5)
        self.entry("Вторая", 7)
        self.heading("РАЗДЕЛ", 7)
        self.heading("РАЗДЕЛ", 5)
        result = self.audit("Первая ... 3\n\nВторая ... 2", "РАЗДЕЛ", "РАЗДЕЛ")
        self.assertEqual(result, {"checked": 2, "errors": [], "warnings": []})

    def test_missing_and_duplicate_targets(self):
        self.entry("Первая", 5)
        self.entry("Вторая", 7)
        self.heading("Раздел 1", 5)
        self.heading("Раздел 2", 5)
        result = self.audit("Первая ... 3\n\nВторая ... 2", "Раздел 1", "Раздел 2")
        self.assertEqual(result["checked"], 0)
        self.assertEqual(len(result["warnings"]), 2)
        self.assertFalse(result["errors"])

    def test_bookmark_collision_with_a_non_heading(self):
        self.entry("Раздел", 5)
        p = self.doc.add_paragraph("Абзац")
        p._p.insert(1, element("bookmarkStart", id=6, name="part5"))
        p._p.append(element("bookmarkEnd", id=6))
        self.heading("Заголовок", 5)
        result = self.audit("Раздел ... 2", "Абзац", "Заголовок")
        self.assertEqual(result["checked"], 0)
        self.assertTrue(result["warnings"])
        self.assertFalse(result["errors"])

    def test_single_heading_cannot_satisfy_two_targets(self):
        self.entry("Раздел", 5)
        self.entry("Дополнение", 7)
        self.heading("ЗАГОЛОВОК", 5)
        self.heading("ЗАГОЛОВОК", 7)
        result = self.audit("Раздел ... 2\n\nДополнение ... 3", "Абзац", "ЗАГОЛОВОК")
        self.assertEqual(result["checked"], 0)
        self.assertEqual(len(result["warnings"]), 2)
        self.assertFalse(result["errors"])

    def test_absence_of_outline(self):
        self.heading("Сведения", 1)
        self.assertEqual(self.audit("Сведения"), {"checked": 0, "errors": [], "warnings": []})
