"""The Office result must be measured, including failures, before any paper adjustment."""
import json
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

from pypdf import PdfReader, PdfWriter
from pypdf.generic import DecodedStreamObject, NameObject
from typst_office.roundtrip import roundtrip, _render
from typst_office.cli import main


def write_pdf(path, width, changed=False):
    writer = PdfWriter()
    page = writer.add_blank_page(width, 288)
    stream = DecodedStreamObject()
    # Full bleed. No text whose rasterization could depend on system fonts.
    stream.set_data((b"0 g " if not changed else b"0.9 g ") + b"0 0 300 300 re f")
    page[NameObject("/Contents")] = writer._add_object(stream)
    writer.write(str(path))


class TestRoundtrip(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.source = self.root / "source.pdf"
        self.dest = self.root / "proof"
        write_pdf(self.source, 215.92)

    def simulate(self, *, changed=False, width=215.96, restore=True):
        def render(office, binary):
            path = office.with_suffix(".pdf")
            write_pdf(path, width, changed)
            return path
        with (patch("typst_office.roundtrip._render", render),
              patch("typst_office.roundtrip.executable", return_value="libreoffice"),
              patch("typst_office.roundtrip.sp.check_output", return_value="test")):
            return roundtrip(self.source, "odt", self.dest, restore_paper=restore)

    def test_strict_by_default(self):
        data = self.simulate(restore=False)
        self.assertFalse(data["accepted"])
        self.assertTrue(data["raw"]["same_raster"])
        self.assertNotIn("restored", data)
        self.assertEqual(data, json.loads((self.dest / "roundtrip.json").read_text()))
        with self.assertRaises(FileExistsError):
            self.simulate()

    def test_restoration_only_changes_bounds(self):
        data = self.simulate()
        self.assertTrue(data["accepted"])
        self.assertFalse(data["raw"]["equal"])
        self.assertTrue(data["restored"]["equal"])
        def stream(stage):
            path = self.dest / data[stage]["file"]
            return PdfReader(path).pages[0].get_contents().get_data()
        self.assertEqual(stream("raw"), stream("restored"))

    def test_large_resize_stays_visible(self):
        data = self.simulate(width=215.75)
        self.assertFalse(data["accepted"])
        self.assertNotIn("restored", data)

    def test_pixel_change_blocks_restoration(self):
        data = self.simulate(changed=True)
        self.assertFalse(data["accepted"])
        self.assertFalse(data["raw"]["same_raster"])
        self.assertNotIn("restored", data)

    def test_no_pdf_means_error(self):
        with patch("typst_office.roundtrip.sp.run") as run:
            run.return_value.returncode = 0
            with self.assertRaises(RuntimeError):
                _render(self.root / "export.pptx", "soffice")
            args = run.call_args.args[0]
            self.assertTrue(any(x.startswith("pdf:impress_pdf_Export:") for x in args))

    def test_cli_exit_codes(self):
        for result in (True, False):
            with patch("typst_office.roundtrip.roundtrip", return_value={"accepted": result}):
                self.assertEqual(main(["roundtrip", "a.pdf", "pptx", "out"]), int(not result))
