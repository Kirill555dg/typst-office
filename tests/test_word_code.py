"""Block code must retain indentation without importing hidden or inline content."""
import json
from pathlib import Path
import shutil
import subprocess
from tempfile import TemporaryDirectory
import unittest

from typst_office.native_tags import Tagged
from typst_office.word_code import match_code


@unittest.skipUnless(shutil.which("typst"), "Requires typst compiler")
class CodeBlocks(unittest.TestCase):
    def compile(self, body):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        source = Path(tmp.name) / "code.typ"
        source.write_text('#set page(paper: "a4")\n= Body\n' + body, encoding="utf-8")
        subprocess.run(["typst", "compile", str(source)], check=True, timeout=30)
        query = json.loads(subprocess.check_output(
            ["typst", "query", str(source), "selector(math.equation).or(raw.where(block: true))"],
            timeout=30))
        return Tagged(source.with_suffix(".pdf")).blocks, query

    def test_syntax_highlighting_blank_lines_tabs_and_inline_code(self):
        blocks, query = self.compile(
            'A `short` word, $x$.\n#hide[#raw("hidden", block: true)]\n'
            '#figure(caption: [Test])[\n```python\n'
            'def total(xs):\n    for x in xs:\n        if x:\n            print("a  b", x)\n\n'
            '    return  0\n```\n]\n'
            '#set raw(tab-size: 4)\n#raw("header:\\n\\titem\\n\\n", block: true)\n')
        selected = match_code(blocks, query)
        self.assertEqual(len(selected), 2)
        visible = [selected[id(node)] for root in blocks
                   for node in root.walk("Code") if id(node) in selected]
        self.assertEqual(visible, [
            'def total(xs):\n    for x in xs:\n        if x:\n            print("a  b", x)\n\n'
            '    return  0', "header:\n    item\n\n"])

    def test_repeat_and_ambiguity(self):
        blocks, query = self.compile(
            '#raw("head\\n  body", block: true)\n#raw("head\\n    body", block: true)')
        selected = match_code(blocks, query)
        self.assertEqual([selected[id(n)] for n in blocks if n.kind == "Code"],
                         ["head\n  body", "head\n    body"])
        with self.assertRaisesRegex(ValueError, "сопоставить"):
            match_code(blocks, [*query, query[0]])
        with self.assertRaisesRegex(ValueError, "сопоставить"):
            match_code(blocks, [])

    def test_build_keeps_native_lines_inside_and_outside_table(self):
        from docx import Document
        from typst_office.build import build

        with TemporaryDirectory() as tmp:
            source = Path(tmp) / "report.typ"
            source.write_text(
                '#set page(paper: "a4")\n= Body\nText before code.\n'
                '#figure(caption: [Test])[\n```python\n'
                'if value:\n    if done:\n        print("a  b")\n\n    return\n```\n]\n'
                'Text before table.\n#table(columns: 1, raw("a:\\n  b\\n\\n  c", block: true))',
                encoding="utf-8")
            dest = Path(tmp) / "out"
            result = build(source, "docx", dest, engine="none")
            self.assertEqual(result["errors"], [])
            doc = Document(dest / "export.docx")
            text, = [p.text for p in doc.paragraphs if p.style.name == "GOSTCode"]
            self.assertEqual(text, 'if value:\n    if done:\n        print("a  b")\n\n    return')
            cell = doc.tables[0].cell(0, 0)
            self.assertEqual(cell.paragraphs[0].style.name, "GOSTCode")
            self.assertEqual(cell.text, "a:\n  b\n\n  c")
