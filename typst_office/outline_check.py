"""Verify printed PAGEREF results against the actual headings of the same PDF."""
from collections import Counter
from contextlib import closing
from pathlib import Path
import re

from docx import Document
import pypdfium2 as pdfium

from .content_check import _clean, INK, MM


def _lines(pdf):
    with pdfium.PdfDocument(pdf) as native:
        for i in range(len(native)):
            with closing(native[i]) as page, closing(page.get_textpage()) as txt:
                body = txt.get_text_bounded(bottom=page.get_bbox()[1] + 20*MM - INK)
                for line in body.splitlines():
                    if clean := _clean(line):
                        yield i+1, clean


def _matches(lines, label, outline):
    """Match complete lines only, allowing wrapped titles and dot leaders."""
    if not label:
        return
    for start, (page, value) in enumerate(lines):
        stop = start+1
        while len(value) < len(label) and label.startswith(value.rstrip("-‐‑")):
            if stop == len(lines) or lines[stop][0] != page:
                break
            value = _clean(value + lines[stop][1])
            stop += 1
        if not outline and value == label:
            yield start, page
        if outline and value.startswith(label):
            number = re.fullmatch(r"[.·]*([0-9]{1,6})", value[len(label):])
            if number:
                yield start, int(number[1])


def _locate(lines, labels):
    # A repeated heading is safe only when its neighbours force one location.
    choices = {idx: list(_matches(lines, *pair)) for idx, pair in labels.items()}
    earliest, found = {}, {}
    for direction in (1, -1):
        previous = -len(lines)-1
        for idx in list(choices)[::direction]:
            match = next((h for h in choices[idx][::direction] if direction*h[0] > previous), None)
            if match is None:
                continue
            previous = direction*match[0]
            if direction == 1:
                earliest[idx] = match
            elif earliest.get(idx) == match:
                found[idx] = match[1]
    return found


def check_outline(docx: Path, pdf: Path) -> dict:
    """Compare field values after editing. The cached numbers in DOCX may be stale."""
    result = {"checked": 0, "errors": [], "warnings": []}
    labels, entries, targets = {}, {}, {}
    doc = Document(docx)
    for idx, p in enumerate(doc.paragraphs):
        style = p.style.style_id
        if style == "GOSTOutline":
            label = p.text.partition("\t")[0].rstrip(". ")
            labels[idx] = _clean(label), True
            instr = "".join(p._p.xpath(".//w:instrText/text()"))
            refs = re.findall(r'\bPAGEREF\s+"?(part[0-9]+)"?(?=\s|$)', instr, re.I)
            entries[idx] = refs[0] if len(refs) == 1 else None
        elif style == "GOSTSection" or style.startswith("Heading"):
            labels[idx] = _clean(p.text), False
            for name in p._p.xpath("./w:bookmarkStart/@w:name"):
                targets[name] = idx
    if not entries:
        return result

    locations = _locate(list(_lines(pdf)), labels)
    counts = Counter(doc.element.body.xpath(".//w:bookmarkStart/@w:name"))
    for ordinal, (idx, ref) in enumerate(entries.items(), 1):
        where = f"Содержание, пункт {ordinal}."
        if ref not in targets or counts[ref] != 1:
            result["warnings"].append(f"{where} Не удалось установить цель поля PAGEREF.")
            continue
        printed = locations.get(idx)
        actual = locations.get(targets[ref])
        if printed is None or actual is None:
            result["warnings"].append(f"{where} Не удалось однозначно определить номер или заголовок в PDF.")
            continue
        result["checked"] += 1
        if printed != actual:
            result["errors"].append(f"{where} Указана с. {printed}, заголовок находится на с. {actual}.")
    return result
