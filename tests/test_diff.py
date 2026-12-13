"""Small programmatic PDF fixtures. No fonts or documents read from the machine."""
import json
import tempfile
import unittest
from pathlib import Path

from PIL import Image
from pypdf import PdfWriter
from pypdf.generic import DecodedStreamObject, DictionaryObject, NameObject, NumberObject

from typst_office.diff_pdf import compare


def write_pdf(path, lines, width=216, height=288, red=0, unit=1):
    writer = PdfWriter()
    font = DictionaryObject({
        NameObject("/Type"): NameObject("/Font"),
        NameObject("/Subtype"): NameObject("/Type1"),
        NameObject("/BaseFont"): NameObject("/Helvetica"),
    })
    for word in lines:
        page = writer.add_blank_page(width, height)
        page[NameObject("/UserUnit")] = NumberObject(unit)
        page[NameObject("/Resources")] = DictionaryObject({
            NameObject("/Font"): DictionaryObject({NameObject("/F"): font}),
        })
        content = DecodedStreamObject()
        content.set_data((
            f"{red / 255} 0 0 rg 10 260 40 10 re f "
            f"0 g BT /F 14 Tf 10 212 Td (Report) Tj 0 -30 Td ({word}) Tj ET"
        ).encode())
        page[NameObject("/Contents")] = writer._add_object(content)
    writer.write(str(path))


class TestDiff(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        base = Path(folder.name)
        self.old = base / "old.pdf"
        self.new = base / "new.pdf"
        self.output = base / "viewer"

    def run_diff(self, expected=True, threshold=0):
        self.assertIs(compare(self.old, self.new, self.output, dpi=72, threshold=threshold), expected)
        data = json.loads((self.output / "report.json").read_text(encoding="utf-8"))
        self.assertIs(data["changed"], expected)
        page = (self.output / "index.html").read_text(encoding="utf-8")
        self.assertNotIn("__REPORT__", page)
        self.assertNotIn("fetch(", page)
        for row in data["pages"]:
            for key in row["images"].values():
                if key:
                    with Image.open(self.output / key) as image:
                        image.verify()
        return data

    def test_equal_and_reused_output(self):
        write_pdf(self.old, ["same", "same"])
        self.new = self.old
        data = self.run_diff(False)
        self.assertEqual(data["summary"]["changed_pixels"], 0)
        self.assertEqual(len(list((self.output / "images").glob("*.png"))), 1)
        with self.assertRaises(FileExistsError):
            compare(self.old, self.old, self.output)

    def test_single_line(self):
        write_pdf(self.old, ["before"])
        write_pdf(self.new, ["after"])
        row = self.run_diff()["pages"][0]
        self.assertEqual(row["status"], "changed")
        self.assertLess(row["bbox"][3] - row["bbox"][1], 20)
        self.assertTrue(0 < row["changed_ratio"] < 0.02)
        with Image.open(self.output / row["images"]["diff"]) as image:
            colors = {c for _, c in image.getcolors(maxcolors=10000)}
            self.assertIn((0, 106, 169), colors)
            self.assertIn((189, 40, 84), colors)

    def test_insert(self):
        write_pdf(self.old, ["A", "B", "C"])
        write_pdf(self.new, ["A", "X", "B", "C"])
        data = self.run_diff()
        self.assertEqual([r["before"] for r in data["pages"]], [1, None, 2, 3])
        self.assertEqual(data["summary"]["added"], 1)
        self.assertEqual(data["summary"]["changes"], [2])
        self.assertEqual(data["summary"]["changed_ratio"], .25)

    def test_delete(self):
        write_pdf(self.old, ["A", "X", "B", "C"])
        write_pdf(self.new, ["A", "B", "C"])
        data = self.run_diff()
        self.assertEqual([r["after"] for r in data["pages"]], [1, None, 2, 3])
        self.assertEqual(data["summary"]["removed"], 1)
        self.assertEqual(data["summary"]["changes"], [2])

    def test_threshold(self):
        write_pdf(self.old, ["A"])
        write_pdf(self.new, ["A"], red=10)
        self.run_diff(False, threshold=10)
        self.output = self.output.with_name("strict")
        data = self.run_diff(threshold=9)
        self.assertEqual(data["pages"][0]["bbox"], [10, 18, 50, 28])
        self.assertEqual(data["pages"][0]["changed_pixels"], 400)

    def test_resize(self):
        write_pdf(self.old, ["A"])
        write_pdf(self.new, ["A"], width=236)
        data = self.run_diff(threshold=255)
        row = data["pages"][0]
        self.assertTrue(row["resized"])
        self.assertEqual(row["changed_pixels"], 20 * 288)
        self.assertEqual(row["compared_pixels"], 236 * 288)

    def test_unit(self):
        write_pdf(self.old, ["A"])
        write_pdf(self.new, ["A"], unit=2)
        row = self.run_diff()["pages"][0]
        self.assertEqual(row["after_size_pt"], [432, 576])
        self.assertEqual(row["after_px"], [432, 576])

    def test_invalid_args(self):
        for args in ({"threshold": -1}, {"threshold": 256}, {"dpi": 0}):
            with self.assertRaises(ValueError):
                compare(self.old, self.new, self.output, **args)
        self.assertFalse(self.output.exists())


if __name__ == "__main__":
    unittest.main()
