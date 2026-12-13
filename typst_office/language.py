"""Language tags carried by the PDF catalogue, structure tree and marked text."""
import re


def language_tag(raw):
    """Keep language, script, region and variants, never guess a locale from the text."""
    if isinstance(raw, str) and re.fullmatch(r"[a-zA-Z]{2,8}(?:-[a-zA-Z0-9]{1,8})*", raw):
        return raw
    return ""


def page_languages(pdf):
    """Map page-local MCIDs to explicit languages, including inline Typst spans."""
    base = language_tag(pdf.root_object.get("/Lang"))
    result = [{} for _ in pdf.pages]
    root = pdf.root_object.get("/StructTreeRoot")
    if not root:
        return result
    numbers = {p.indirect_reference.idnum: i for i, p in enumerate(pdf.pages)}

    def remember(n, mcid, lang):
        if n is not None and isinstance(mcid, int) and lang:
            if lang.lower() == base.lower():
                result[n].pop(mcid, None)
            else:
                result[n][mcid] = lang

    # An entire paragraph may use /Lang on the structure element rather than BDC.
    seen = set()
    stack = [(root, None, base)]
    while stack:
        node, n, lang = stack.pop()
        node = node.get_object()
        if isinstance(node, int):
            remember(n, node, lang)
        elif isinstance(node, (dict, list)) and id(node) not in seen:
            seen.add(id(node))
            if isinstance(node, list):
                stack.extend((child, n, lang) for child in node)
                continue
            if "/Pg" in node:
                n = numbers.get(getattr(node.raw_get("/Pg"), "idnum", None))
            lang = language_tag(node.get("/Lang")) or lang
            if "/MCID" in node and "/Stm" not in node:
                remember(n, node["/MCID"], lang)
            if "/K" in node:
                stack.append((node["/K"], n, lang))

    for n, page in enumerate(pdf.pages):
        content = page.get_contents()
        if content is None or b"/Lang" not in content.get_data():
            continue
        for args, op in content.operations:
            if op == b"BDC" and len(args) == 2 and isinstance(args[1], dict):
                remember(n, args[1].get("/MCID"), language_tag(args[1].get("/Lang")))
    return result
