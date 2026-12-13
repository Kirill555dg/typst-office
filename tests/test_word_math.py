"""Small input trees in the form returned by typst query main.typ math.equation."""
from io import BytesIO
import unittest

from docx import Document

from typst_office.word_math import M, omml


def sym(value):
    return {"func": "symbol", "text": value}


def seq(*parts):
    return {"func": "sequence", "children": list(parts)}


def sub(name):
    return {"func": "attach", "base": sym(name), "b": sym("i")}


def equation(body, block=False):
    return {"func": "equation", "block": block, "body": body}


class MathConversion(unittest.TestCase):
    def test_fraction_with_subscripts_in_a_word_paragraph(self):
        # $ p_i = k_i / n_i, $
        body = seq(sub("p"), {"func": "space"}, sym("="),
                   {"func": "frac", "num": sub("k"), "denom": sub("n")}, sym(","))
        doc = Document()
        doc.add_paragraph()._p.append(omml(equation(body, block=True)))
        buf = BytesIO()
        doc.save(buf)
        formula = Document(buf).paragraphs[0]._p.find(M + "oMath")
        self.assertEqual(len(formula.findall(".//" + M + "sSub")), 3)
        frac = formula.find(M + "f")
        self.assertEqual("".join(frac.find(M + "num").itertext()), "ki")
        self.assertEqual("".join(frac.find(M + "den").itertext()), "ni")
        self.assertEqual("".join(formula.itertext()), "pi=kini,")

    def test_subscript_superscript_radical_and_parentheses(self):
        power = dict(sub("n"), t={"func": "text", "text": "2"})
        pair = {"func": "lr", "body": seq(sym("("), power, sym(")"))}
        root = {"func": "root", "radicand": pair}
        m = omml(equation(root))
        self.assertIsNotNone(m.find(".//" + M + "degHide"))
        self.assertIsNotNone(m.find(".//" + M + "sSubSup"))
        self.assertEqual("".join(m.itertext()), "(ni2)")
        indexed = omml(equation(dict(root, index={"func": "text", "text": "3"})))
        self.assertIsNone(indexed.find(".//" + M + "degHide"))
        self.assertEqual("".join(indexed.itertext()), "3(ni2)")

    def test_no_partial_formula_for_unsupported_or_malformed_nodes(self):
        for body in ({"func": "mat"}, {"func": "frac", "num": sym("x")},
                     dict(sub("x"), tl=sym("y")), {"func": "frac", "num": seq(), "denom": sym("x")},
                     None):
            with self.subTest(body=body):
                self.assertIsNone(omml(equation(seq(sym("x"), sym("="), body))))
        self.assertIsNone(omml({"func": "text", "text": "plain"}))
        self.assertIsNone(omml(equation(seq())))
