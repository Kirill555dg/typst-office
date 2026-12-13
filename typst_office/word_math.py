"""Small, loss-averse subset of Typst's resolved math.equation JSON → Office Math."""
from lxml import etree

M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"


def _arg(parent, tag, node):
    child = etree.SubElement(parent, M + tag)
    _emit(child, node)
    if not len(child):
        raise ValueError("Empty mathematical argument")


def _emit(parent, node):
    if not isinstance(node, dict):
        raise ValueError("Expected a math node")
    kind = node["func"]
    if kind == "sequence":
        for child in node["children"]:
            _emit(parent, child)
    elif kind == "space":
        # Typst source spaces in ordinary math are ignored. Word spaces operators itself.
        return
    elif kind in ("symbol", "text"):
        value = node["text"]
        if not isinstance(value, str) or not value:
            raise ValueError("Missing symbol")
        run = etree.SubElement(parent, M + "r")
        if kind == "text":
            props = etree.SubElement(run, M + "rPr")
            etree.SubElement(props, M + "sty").set(M + "val", "p")
        text = etree.SubElement(run, M + "t")
        text.text = value
        if value.strip() != value:
            text.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    elif kind == "frac":
        fraction = etree.SubElement(parent, M + "f")
        _arg(fraction, "num", node["num"])
        _arg(fraction, "den", node["denom"])
    elif kind == "attach":
        # Reject prescripts, primes and accent-like attachments instead of dropping them.
        if node.keys() - {"func", "base", "b", "t"}:
            raise ValueError("Unsupported attachment")
        scripts = ("b" in node, "t" in node)
        tag = {(True, False): "sSub", (False, True): "sSup", (True, True): "sSubSup"}[scripts]
        attached = etree.SubElement(parent, M + tag)
        _arg(attached, "e", node["base"])
        if "b" in node:
            _arg(attached, "sub", node["b"])
        if "t" in node:
            _arg(attached, "sup", node["t"])
    elif kind == "lr":
        # The delimiters already occur as the first and last children in the resolved tree.
        _emit(parent, node["body"])
    elif kind == "root":
        radical = etree.SubElement(parent, M + "rad")
        if "index" in node:
            _arg(radical, "deg", node["index"])
        else:
            props = etree.SubElement(radical, M + "radPr")
            etree.SubElement(props, M + "degHide").set(M + "val", "1")
            etree.SubElement(radical, M + "deg")
        _arg(radical, "e", node["radicand"])
    elif kind == "op" and node.get("limits") is False and node["text"]["func"] == "text":
        _emit(parent, node["text"])
    else:
        raise ValueError("Unsupported mathematical element")


def omml(equation: dict):
    """Return one m:oMath for a whole math.equation, or None without a partial result.

    Caller owns the paragraph, alignment and equation number. Keep unsupported entries
    in the query sequence when matching them to PDF /Formula structure elements.
    """
    if not isinstance(equation, dict) or equation.get("func") != "equation":
        return None
    math = etree.Element(M + "oMath", nsmap={"m": M[1:-1]})
    try:
        _emit(math, equation["body"])
    except (ValueError, KeyError, TypeError, RecursionError):
        return None
    return math if len(math) else None
