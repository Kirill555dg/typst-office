"""Writer conversion contracts without a mandatory LibreOffice installation."""
from pathlib import Path
import subprocess as sp
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from typst_office.odt import _MIME, _NS
from typst_office.writer import to_odt


class WriterTest(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.src = self.root / "Мой пример.docx"
        self.src.write_bytes(b"generated")
        self.dest = self.root / "result.odt"

    def convert(self, body):
        def fake(args, **kw):
            self.assertEqual(args[0], "soffice")
            self.assertTrue(args[1].startswith("-env:UserInstallation=file:"))
            self.assertIn("odt:writer8", args)
            self.assertEqual(Path(args[-1]), self.src)
            folder = Path(args[args.index("--outdir") + 1])
            declarations = " ".join(f'xmlns:{k}="{v}"' for k, v in _NS.items())
            with ZipFile(folder / (self.src.stem + ".odt"), "w") as archive:
                archive.writestr("mimetype", _MIME)
                archive.writestr("content.xml", (
                    f"<office:document-content {declarations}><office:body><office:text>{body}"
                    "</office:text></office:body></office:document-content>"))
            return sp.CompletedProcess(args, 0)
        with patch("typst_office.writer.sp.run", side_effect=fake):
            to_odt(self.src, self.dest, "soffice")

    def test_reject_image_with_description_or_frame_text(self):
        with self.assertRaisesRegex(ValueError, "абзацев"):
            self.convert("<text:p> <draw:frame><draw:image/><svg:title>Picture</svg:title>"
                         "<draw:text-box><text:p>Floating text</text:p></draw:text-box>"
                         "</draw:frame></text:p>")
        self.assertFalse(self.dest.exists())

    def test_text_published_once(self):
        self.convert("<text:p><text:span>Пример</text:span></text:p>")
        self.assertTrue(self.dest.is_file())
        self.assertEqual(self.src.read_bytes(), b"generated")
        with self.assertRaises(FileExistsError):
            self.convert("<text:p/>")

    def test_zero_exit_with_missing_output(self):
        with patch("typst_office.writer.sp.run", return_value=sp.CompletedProcess([], 0)):
            with self.assertRaises(RuntimeError):
                to_odt(self.src, self.dest, "soffice")
        self.assertFalse(self.dest.exists())
