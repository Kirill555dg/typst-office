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


def _sheet(page, unit, index, form_pages, first_number, errors):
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
        if index < first_number and number:
            label = "На титульном листе" if index == 1 else "На бланке"
            errors.append(f"С. {index}. {label} напечатан колонтитул с текстом.")
        elif index >= first_number and number != str(index):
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


def check_render(docx: Path, pdf: Path, *, form_pages: int = 0, first_number=None, tables=None):
    """Check ordinary text and headings after rendering; page breaks may move."""
    errors, warnings = [], []
    if first_number is None:
        first_number = 2 if form_pages else 1
    stats = dict(pages=0, form_pages=form_pages, first_numbered_page=first_number, paragraphs=0, headings=0,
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
                                     i+1, form_pages, first_number, errors))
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
    _check_data_rows(docx, joined, stats, errors, warnings,
                     column_matches=set((tables or {}).get("column_matches", ())))
    if not stats["paragraphs"]:
        errors.append("В документе нет проверяемых абзацев.")
    if stats["inline_exceptions"]:
        warnings.append("Отдельно сверьте математические выражения и сноски.")
    return {"errors": errors, "warnings": warnings, "stats": stats}


def _check_data_rows(docx, joined, stats, errors, warnings, *, column_matches=()):
    """Check compact rows in logical order. Wrapped cells may interleave in a PDF."""
    from docx import Document
    from docx.table import _Cell
    stats["data_rows"] = 0
    position = 0
    for i, table in enumerate(Document(docx).tables, 1):
        active = set()
        for j, row in enumerate(table.rows, 1):
            if row._tr.xpath(".//w:tblHeader"):
                active.clear()
                continue
            # row.cells repeats the origin cell for every vertical continuation.
            # Check the physical cells so an omitted value or broken merge is visible.
            cells = []
            following = set()
            for col, tc in enumerate(row._tr.tc_lst):
                cell = _Cell(tc, table)
                if tc.vMerge is not None:
                    following.add(col)
                if tc.vMerge == "continue":
                    if col not in active or cell.text.strip():
                        errors.append(f"Таблица {i}, строка {j}, столбец {col+1}. "
                                      "Некорректное продолжение объединённой ячейки.")
                else:
                    cells.append(cell)
            active = following
            if not cells:
                continue
            if not all(p.style.name == "GOSTCell" for cell in cells for p in cell.paragraphs):
                continue
            values = [_clean(cell.text) for cell in cells]
            if not all(values) or (i not in column_matches and max(map(len, values)) > 16):
                warnings.append(f"Таблица {i}, строка {j}. Проверьте длинные или пустые ячейки вручную.")
                continue
            key = "".join(values)
            stats["data_rows"] += 1
            start = joined.find(key, position)
            # Wrapped cells may interleave in a linear PDF extraction. Still
            # advance the search cursor for each row found in reading order.
            if start == -1 and i not in column_matches:
                errors.append(f"Таблица {i}, строка {j}. Проверьте текст, переносы и порядок ячеек в PDF.")
            elif start >= 0:
                position = start + len(key)


def check_slides(pptx, pdf):
    """Check text on its own slide, ignoring changes in line wrapping."""
    from pptx import Presentation
    deck = Presentation(pptx)
    errors = []
    stats = {"slides": len(deck.slides), "paragraphs": 0, "missing": 0}
    with pdfium.PdfDocument(pdf) as native:
        if len(native) != len(deck.slides):
            errors.append("Изменилось число слайдов.")
        for i, slide in enumerate(deck.slides):
            if i >= len(native):
                break
            with closing(native[i]) as page, closing(page.get_textpage()) as txt:
                sheet = _clean(txt.get_text_bounded())
                if (abs(page.get_width() - deck.slide_width.pt) > 1 or
                        abs(page.get_height() - deck.slide_height.pt) > 1):
                    errors.append(f"Слайд {i+1}. Изменился размер слайда.")
            for j, shape in enumerate(slide.shapes, 1):
                if not shape.has_text_frame:
                    continue
                for p in shape.text_frame.paragraphs:
                    fragment = _clean(p.text)
                    if not fragment:
                        continue
                    stats["paragraphs"] += 1
                    if fragment not in sheet:
                        stats["missing"] += 1
                        errors.append(f"Слайд {i+1}, блок {j}. Не найден текст из PPTX.")
    return {"stats": stats, "errors": errors, "warnings": []}
