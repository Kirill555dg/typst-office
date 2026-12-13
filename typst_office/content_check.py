"""Audit the text and physical margins of a native Word document rendered to PDF."""
from bisect import bisect_right
from contextlib import closing
from pathlib import Path
import re
import unicodedata
from zipfile import ZipFile

from lxml import etree
import pypdfium2 as pdfium
import pypdfium2.raw as pdfapi
from pypdf import PdfReader

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
MM = 72 / 25.4
# Ink can project slightly beyond its advance box (italic, terminal punctuation).
INK = 1.5
STYLES = {"Normal", "GOSTSection", "GOSTList", "GOSTReference", "GOSTCaption",
          "GOSTNote", "Heading1", "Heading2", "Heading3", "Heading4"}


def _clean(text):
    # PDFium represents some discretionary and hard end-of-line hyphens as STX.
    value = unicodedata.normalize("NFKC", text)
    value = re.sub(r"[\s\u200b\u00ad\x02]+", "", value)
    return re.sub(r"(?<=[^\W\d_])[-‐‑](?=[^\W\d_])", "", value)


def _paragraphs(docx, stats):
    with ZipFile(docx) as z:
        if z.getinfo("word/document.xml").file_size > 64 * 1024**2:
            raise ValueError("Слишком большой файл document.xml.")
        tree = etree.fromstring(z.read("word/document.xml"),
                                etree.XMLParser(resolve_entities=False, no_network=True))
    for index, p in enumerate(tree.find(W + "body").findall(W + "p"), 1):
        style = p.find(W+"pPr/"+W+"pStyle")
        name = style.get(W + "val") if style is not None else "Normal"
        if name not in STYLES:
            continue
        chunks = [""]
        for node in p.iter():
            if node.tag in (M + "oMath", W + "footnoteReference", W + "endnoteReference"):
                chunks.append("")
                stats["inline_exceptions"] += 1
            elif node.tag == W + "t" and next(node.iterancestors(W + "p")) is p:
                # Also visit w:t under w:hyperlink, but never field instructions.
                chunks[-1] += node.text or ""
        parts = [s for item in chunks if (s := _clean(item))]
        if parts:
            yield index, name, parts


def _sheet(page, unit, index, form_pages, errors):
    width, height = (n*unit for n in page.get_size())
    if abs(width - 210*MM) > 1 or abs(height - 297*MM) > 1:
        errors.append(f"С. {index}. Ожидается книжный формат A4.")
    if page.get_rotation() or unit != 1:
        errors.append(f"С. {index}. Проверьте поворот или нестандартный масштаб страницы.")
    footer = 20*MM - INK
    left, bottom, right, top = page.get_bbox()
    with closing(page.get_textpage()) as txt:
        body = _clean(txt.get_text_bounded(bottom=bottom+footer/unit))
        number = txt.get_text_bounded(top=bottom+footer/unit).strip()
        if index == 1 and form_pages and number:
            errors.append("С. 1. На титуле напечатан колонтитул с текстом.")
        elif index > 1 and number != str(index):
            errors.append(f"С. {index}. Внизу страницы нет корректного номера.")
        if index <= form_pages:
            return ""
        bounds = []
        folio = []
        for i in range(txt.count_chars()):
            value = pdfapi.FPDFText_GetUnicode(txt, i)
            if value < 32 or value > 0x10ffff or chr(value).isspace():
                continue
            x0, y0, x1, y1 = txt.get_charbox(i)
            if x1 <= x0 or y1 <= y0:
                continue
            if ((y0 + y1)/2 - bottom)*unit < footer and number == str(index):
                folio.extend([x0, x1])
            else:
                bounds.append(((x0-left)*unit, (right-x1)*unit, (top-y1)*unit, (y0-bottom)*unit))
        if folio and abs((max(folio)+min(folio))/2 - left - (width+15*MM)/2) > 3:
            errors.append(f"С. {index}. Номер смещён от центра полосы набора.")
        for side, expected, values in zip(("левое", "правое", "верхнее", "нижнее"),
                                           (30, 15, 20, 20), zip(*bounds)):
            actual = min(values)
            if actual < expected*MM - INK:
                errors.append(f"С. {index}. Текст заходит на {side} поле. "
                              f"До края {actual/MM:.1f} мм, ожидается от {expected} мм.")
        return body


def check_render(docx: Path, pdf: Path, *, form_pages: int = 0):
    """Check ordinary text and headings after rendering; page breaks may move."""
    errors, warnings = [], []
    stats = dict(pages=0, form_pages=form_pages, paragraphs=0, headings=0,
                 missing=0, inline_exceptions=0)
    with pdfium.PdfDocument(pdf) as native, Path(pdf).open("rb") as stream:
        if type(form_pages) is not int or not 0 <= form_pages < len(native):
            raise ValueError("Число бланков должно быть меньше объёма документа.")
        reader = PdfReader(stream)
        stats["pages"] = len(native)
        sheets, offsets = [], [0]
        for i in range(len(native)):
            with closing(native[i]) as page:
                sheets.append(_sheet(page, float(reader.pages[i].user_unit),
                                     i+1, form_pages, errors))
            offsets.append(offsets[-1]+len(sheets[-1]))
    joined = "".join(sheets)
    cursor = 0
    for index, style, parts in _paragraphs(docx, stats):
        stats["paragraphs"] += 1
        if style.startswith("Heading") or style == "GOSTSection":
            stats["headings"] += 1
        for k, part in enumerate(parts):
            if k == 0 and style in ("GOSTSection", "Heading1"):
                # An entry in a table of contents cannot substitute for a missing section.
                found = next((pos for pos in offsets[:-1] if pos >= cursor
                              and joined.startswith(part, pos)), -1)
            else:
                found = joined.find(part, cursor)
            if found == -1:
                stats["missing"] += 1
                near = min(len(sheets), bisect_right(offsets, cursor))
                errors.append(f"Абзац DOCX {index} ({style}), поиск с с. {near}. "
                              "Текст изменён, пропущен или нарушен порядок.")
                break
            cursor = found + len(part)
    if not stats["paragraphs"]:
        errors.append("В документе нет проверяемых абзацев.")
    if stats["inline_exceptions"]:
        warnings.append("Отдельно сверьте математические выражения и сноски.")
    return {"errors": errors, "warnings": warnings, "stats": stats}
