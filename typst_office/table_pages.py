"""Find unlabelled table continuations in an editor's PDF using the generated DOCX grid."""
from __future__ import annotations

from bisect import bisect_right
from collections import Counter
from contextlib import closing
from dataclasses import dataclass
from itertools import accumulate
from pathlib import Path
import re

from docx import Document
from docx.table import _Cell
import pypdfium2 as pdfium
import pypdfium2.raw as pdfapi

from .content_check import _clean, INK, MM, W


@dataclass
class _Part:
    physical: int
    label: str
    caption: str
    start: int
    edges: list[float]
    header: list[tuple]
    rows: list[tuple]
    forbidden: set[int]


def _parts(doc, errors):
    counts = {}
    section = doc.sections[-1]
    for physical, table in enumerate(doc.tables, 1):
        p = table._tbl.getprevious()
        if p is None or p.tag != W+"p" or p.xpath("./w:pPr/w:pStyle/@w:val") != ["GOSTCaption"]:
            continue
        caption = "".join(p.xpath(".//w:t/text()"))
        match = re.match(r"(Таблица|Продолжение таблицы)\s+([0-9А-ЯЁ.]+)", caption)
        if not match:
            continue
        label = match[2].rstrip(".")
        continuation = match[1] == "Продолжение таблицы"
        if continuation != (label in counts):
            errors.append(f"Таблица {label}. Нарушена последовательность подписей частей.")
            continue
        start = counts.get(label, 0)
        header, rows, forbidden = [], [], set()
        for row in table.rows:
            cells = row._tr.tc_lst
            texts = tuple("" if tc.vMerge == "continue" else _clean(_Cell(tc, table).text) for tc in cells)
            if row._tr.xpath("./w:trPr/w:tblHeader"):
                header.append(texts)
            else:
                if any(c.vMerge == "continue" for c in cells):
                    forbidden.add(len(rows))
                rows.append(texts)
        counts[label] = start + len(rows)
        # Native tables are fixed-width and centred within the text block.
        widths = [col.width.pt for col in table.columns]
        left = (section.page_width.pt + section.left_margin.pt - section.right_margin.pt - sum(widths))/2
        edges = list(accumulate(widths[:-1], initial=left))[1:]
        yield _Part(physical, label, _clean(caption), start, edges, header, rows, forbidden)


def _sheets(pdf):
    """Keep x positions so wrapped cells can be read down one column at a time."""
    with pdfium.PdfDocument(pdf) as native:
        for i in range(len(native)):
            with closing(native[i]) as page, closing(page.get_textpage()) as txt:
                chars, xs, spaces = [], [], set()
                bottom = page.get_bbox()[1] + 20*MM - INK
                for j in range(txt.count_chars()):
                    value = pdfapi.FPDFText_GetUnicode(txt, j)
                    if value > 0x10ffff:
                        continue
                    if chr(value).isspace():
                        spaces.add(len(chars))
                        continue
                    if value < 32:
                        continue
                    left, low, right, high = txt.get_charbox(j)
                    if (low + high)/2 < bottom:  # exclude the page number
                        continue
                    for char in _clean(chr(value)):
                        chars.append(char)
                        xs.append((left + right)/2)
                yield "".join(chars), xs, spaces


def _whole_label(part, text, end, spaces):
    # "Continuation 1" must not also match "Continuation 10". A separated
    # digit (e.g. the first header cell) belongs to the table, not its label.
    if not part.caption.endswith(part.label):
        return True
    if any(i in spaces for i in range(end-len(part.label)+1, end)):
        return False
    return end in spaces or not re.match(r"\.?\d", text[end:end+2])


def _columns(text, xs, edges):
    if not edges:
        return [_clean(text)]
    streams = [[] for _ in range(len(edges)+1)]
    for char, x in zip(text, xs):
        streams[bisect_right(edges, x)].append(char)
    return [_clean("".join(chars)) for chars in streams]


def _shape(rows, edges):
    if not edges:
        return ["".join("".join(row) for row in rows)]
    return ["".join(col) for col in zip(*rows)]


def _groups(part, edges):
    # A vertically centred value may first appear after the page break.
    # Match an entire connected group of merged rows before allowing a cut.
    start = 0
    for stop in range(1, len(part.rows)+1):
        if stop not in part.forbidden:
            yield stop, _shape(part.rows[start:stop], edges)
            start = stop


def _locate(part, sheets, page, end, edges):
    """Only accept consecutive matches, never search for isolated values elsewhere."""
    head = _shape(part.header, edges) if part.header else []
    groups = _groups(part, edges)
    stop, remaining = next(groups, (0, []))
    index, cuts = 0, []
    for n in range(page, len(sheets)):
        text, xs, _ = sheets[n]
        offset = end if n == page else 0
        columns = _columns(text[offset:], xs[offset:], edges)
        if n == page and not any(columns):
            cuts.append((n+1, 0))
            continue
        if head:
            if len(head) != len(columns):
                return None
            if all(col.startswith(val) for col, val in zip(columns, head)):
                columns = [col[len(val):] for col, val in zip(columns, head)]
            elif n == page:
                return None
        if n > page and not any(columns):
            return None
        while len(remaining) == len(columns) and all(c.startswith(v) for c, v in zip(columns, remaining)):
            columns = [c[len(v):] for c, v in zip(columns, remaining)]
            index = stop
            if index == len(part.rows):
                return cuts
            stop, remaining = next(groups)
        # A partial row must resume exactly after the next repeated header.
        if len(remaining) != len(columns) or not all(v.startswith(c) for c, v in zip(columns, remaining)):
            return None
        remaining = [v[len(c):] for c, v in zip(columns, remaining)]
        cuts.append((n+1, index))
    return None


def analyze_tables(docx: Path, pdf: Path) -> dict:
    """Suggest additional 1-based data-row boundaries, relative to each whole table."""
    errors, warnings, breaks = [], [], {}
    parts = list(_parts(Document(docx), errors))
    report = {"tables": len({p.label for p in parts}), "errors": errors,
              "warnings": warnings, "breaks": breaks, "column_matches": []}
    if not parts:
        return report
    sheets = list(_sheets(pdf))
    captions = Counter(p.caption for p in parts)
    places = {}
    for part in parts:
        where = f"Таблица {part.label}"
        if part.caption not in places:
            # PDFium can replace a hyphen between letters with a discretionary break.
            pattern = re.sub(r"(?<=[^\W\d_])(?=[^\W\d_])", "[-‐‑]?", re.escape(part.caption))
            hits = [(n, m.end()) for n, (s, _, spaces) in enumerate(sheets)
                    for m in re.finditer(pattern, s)
                    if _whole_label(part, s, m.end(), spaces)]
            places[part.caption] = iter(hits if len(hits) == captions[part.caption] else ())
        place = next(places[part.caption], None)
        if place is None:
            warnings.append(f"{where}. Не удалось однозначно найти подпись в PDF.")
            continue
        page, end = place
        if not part.rows or any(not any(values) and i not in part.forbidden
                                for i, values in enumerate(part.rows)):
            warnings.append(f"{where}, с. {page+1}. Нельзя установить положение пустых строк в PDF.")
            continue
        matches = _locate(part, sheets, page, end, part.edges)
        if matches is not None and part.edges:
            report["column_matches"].append(part.physical)
        elif matches is None and part.edges:
            matches = _locate(part, sheets, page, end, [])
        if matches is None:
            warnings.append(f"{where}, с. {page+1}. Проверьте расположение строк вручную.")
            continue
        previous = 0
        for sheet, row in matches:
            if row <= previous:
                errors.append(f"{where}, с. {sheet}. Не удалось перенести строку или объединённую "
                              "группу целиком вместе с подписью.")
                continue
            cut = part.start + row
            breaks.setdefault(part.label, []).append(cut)
            errors.append(f"{where}, с. {sheet+1}. Нет подписи продолжения. "
                          f"Добавьте разрыв после строки данных {cut}.")
            previous = row
    return report
