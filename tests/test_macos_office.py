"""Contract tests for the optional Office renderer. CI does not launch GUI apps."""
from pathlib import Path
import subprocess as sp
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from typst_office.macos_office import export_pdf


class MacOfficeTest(unittest.TestCase):
    def setUp(self):
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)
        self.output = self.root / "Контроль.pdf"
        for name in ("Word", "Powerpoint"):
            (self.root / "Library" / "Containers" / f"com.microsoft.{name}" / "Data" / "tmp").mkdir(parents=True)
        for setting in (patch("sys.platform", "darwin"), patch.object(Path, "home", return_value=self.root)):
            setting.start()
            self.addCleanup(setting.stop)

    def test_application_receives_only_copy(self):
        for suffix, app, command in (("docx", "Word", "file format format PDF"),
                                     ("pptx", "PowerPoint", "as save as PDF")):
            with self.subTest(suffix=suffix):
                sample = self.root / f'Образец "№ 1".{suffix}'
                sample.write_bytes(b"example")
                rendered = self.root / f"out-{suffix}.pdf"

                def fake(args, *, input, **options):
                    self.assertEqual(args[:2], ["/usr/bin/osascript", "-"])
                    copy, target = map(Path, args[2:4])
                    self.assertNotEqual(copy, sample)
                    self.assertNotEqual(target, rendered)
                    self.assertEqual(copy.read_bytes(), sample.read_bytes())
                    self.assertEqual(copy.name, args[4])
                    self.assertEqual(target.parent, copy.parent)
                    self.assertIn(command, input)
                    self.assertNotIn(str(sample), input)
                    self.assertNotIn("active document", input)
                    self.assertNotIn("active presentation", input)
                    self.assertNotIn("quit", input)
                    self.assertIn("full name of docRef", input)
                    copy.write_bytes(b"changed")
                    target.write_bytes(b"%PDF-1.7")
                    return sp.CompletedProcess(args, 0, "16.0\n", "")

                with patch("subprocess.run", side_effect=fake) as run:
                    self.assertEqual(export_pdf(sample, rendered), f"Microsoft {app} 16.0")
                    self.assertFalse(Path(run.call_args.args[0][2]).exists())
                self.assertEqual(rendered.read_bytes(), b"%PDF-1.7")
                self.assertEqual(sample.read_bytes(), b"example")

    def test_no_overwrite_and_unsupported_platform(self):
        with patch("subprocess.run") as run:
            with self.assertRaises(ValueError):
                export_pdf(self.root / "a.odt", self.output)
            sample = self.root / "a.docx"
            self.output.write_bytes(b"original")
            with self.assertRaises(FileExistsError):
                export_pdf(sample, self.output)
            self.assertEqual(self.output.read_bytes(), b"original")
            with patch("sys.platform", "linux"), self.assertRaises(OSError):
                export_pdf(sample, self.output)
            run.assert_not_called()

    def test_dialog_or_missing_pdf_fails(self):
        sample = self.root / "a.docx"
        sample.write_bytes(b"example")
        with patch("subprocess.run", return_value=sp.CompletedProcess([], 1, "", "Private (-1743)\n")):
            with self.assertRaisesRegex(RuntimeError, "-1743") as exc:
                export_pdf(sample, self.output)
            self.assertNotIn("Private", str(exc.exception))
        with patch("subprocess.run", return_value=sp.CompletedProcess([], 0, "16.0", "")):
            with self.assertRaises(RuntimeError):
                export_pdf(sample, self.output)
        with patch("subprocess.run", side_effect=sp.TimeoutExpired("osascript", 10)):
            with self.assertRaises(TimeoutError):
                export_pdf(sample, self.output)
        self.assertFalse(self.output.exists())


if __name__ == "__main__":
    unittest.main()
