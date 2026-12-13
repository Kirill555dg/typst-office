"""Reconstruct editable title and assignment lines from a printed PDF form.

This is an approximation for review, not a way to replace a required university original.
Only horizontal text and rules and small embedded images are supported.
"""
from __future__ import annotations

from contextlib import closing
from dataclasses import dataclass, field
from io import BytesIO
from math import isclose, isfinite

from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.shared import Pt
import pypdfium2 as pdfium
import pypdfium2.raw as pdf


@dataclass
class _Fragment:
    x: float
    end: float
    baseline: float
    size: float
    text: str = ""
    bold: bool = False
    italic: bool = False
    image: BytesIO | None = None


@dataclass
class _Row:
    baseline: float
    parts: list[_Fragment] = field(default_factory=list)
    lines: list[tuple[float, float]] = field(default_factory=list)


def _objects(page, text):
    """Project depth-first PDFium objects from their immediate form to the sheet."""
    max_depth = 15
    transforms = [pdfium.PdfMatrix()]
    for obj in page.get_objects(textpage=text, max_depth=max_depth):
        parent = transforms[obj.level]
        local = obj.get_matrix()
        # PDFium already includes the object's own matrix in its bounds.
        # Text origins and font scales, however, need the composed matrix.
        matrix = local.multiply(parent)
        if obj.type != pdf.FPDF_PAGEOBJ_FORM:
            yield obj, parent.on_rect(*obj.get_bounds()), matrix
            continue
        if obj.level + 1 >= max_depth:
            raise ValueError("Превышена глубина вложенности бланков PDF.")
        a, b, c, d, _, _ = local.get()
        if (not all(map(isfinite, matrix.get())) or min(a, d) <= 0
                or max(abs(b), abs(c)) > 1e-5 or not isclose(a, d, rel_tol=1e-5)):
            raise ValueError("Для вложенного бланка поддерживаются только сдвиг и пропорциональный масштаб.")
        transforms[obj.level + 1:] = [matrix]


def _rows(page, bottom):
    left, _, right, top = page.get_bbox()
    if page.get_rotation():
        raise ValueError("Разверните страницу бланка перед экспортом.")
    spans, rules = [], []
    with closing(page.get_textpage()) as text:
        for obj, (x0, y0, x1, y1), matrix in _objects(page, text):
            a, b, c, d, x, y = matrix.get()
            if obj.type == pdf.FPDF_PAGEOBJ_PATH:
                if y1 - y0 <= 1.6 and x1 - x0 >= 4:
                    rules.append((top - (y1+y0)/2, x0-left, x1-left))
            elif obj.type == pdf.FPDF_PAGEOBJ_IMAGE:
                if x1-x0 > (right-left)/2 or y1-y0 > page.get_height()/3:
                    raise ValueError("Крупное изображение на бланке. Нужен оригинал с текстовым слоем.")
                w, h = obj.get_px_size()
                if w * h > 65_000_000:
                    raise ValueError("Изображение на бланке слишком велико.")
                data = BytesIO()
                obj.extract(data)
                data.seek(0)
                spans.append(_Fragment(x0-left, x1-left, top-y0, y1-y0, image=data))
            elif obj.type == pdf.FPDF_PAGEOBJ_TEXT:
                if pdf.FPDFTextObj_GetTextRenderMode(obj) == 3:
                    continue
                value = obj.extract().strip().replace("\x02", "-")
                if not value or (top-y > bottom and value.isdigit()):
                    continue
                if abs(b) > .001 or abs(c) > .001 or min(a, d) <= 0:
                    raise ValueError("На бланке обнаружен повёрнутый текст.")
                font = obj.get_font()
                name = font.get_base_name().lower()
                size = round(obj.get_font_size() * d * 2) / 2
                spans.append(_Fragment(x-left, x1-left, top-y, size, value,
                                       font.get_weight() >= 600 or "bold" in name,
                                       "italic" in name or "oblique" in name))
    if not any(s.text for s in spans):
        raise ValueError("На бланке нет редактируемого текста.")
    rows = []
    # Labels and values on a signature line sometimes differ by about 2 pt.
    for span in sorted(spans, key=lambda s: s.baseline):
        if not rows or span.baseline - rows[-1].baseline > 2.5:
            rows.append(_Row(span.baseline))
        rows[-1].parts.append(span)
    for y, start, end in rules:
        row = min(rows, key=lambda r: abs(r.baseline - y))
        if -1 <= y - row.baseline <= 6:
            row.lines.append((start, end))
        else:
            rows.append(_Row(y, lines=[(start, end)]))
    return sorted(rows, key=lambda r: r.baseline)


def _fill(p, row, left, width):
    """Use native tab stops and solid leaders for the unfilled fields."""
    parts = sorted(row.parts, key=lambda s: s.x)
    fmt = p.paragraph_format
    if len(parts) == 1 and not row.lines:
        first = parts[0]
        if abs(first.x + first.end - (2 * left + width)) < 5:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif first.end > left + width - 2 and first.x > left + width/2:
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        else:
            fmt.left_indent = Pt(max(0, first.x-left))
    else:
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    # Keep a small reserve for Word's rounding of the column boundary.
    end = left + width - 2
    pos = left

    def tab(to, solid=False, right=False):
        nonlocal pos
        to = min(to, end)
        if to - pos > 3:
            fmt.tab_stops.add_tab_stop(Pt(to-left),
                WD_TAB_ALIGNMENT.RIGHT if right else WD_TAB_ALIGNMENT.LEFT,
                WD_TAB_LEADER.LINES if solid else WD_TAB_LEADER.SPACES)
            p.add_run("\t").font.size = Pt(10)
            pos = to

    def gap(to):
        for start, stop in sorted(row.lines):
            if min(to, stop) - max(pos, start) > 5:
                tab(start)
                tab(min(to, stop), solid=True)

    for i, part in enumerate(parts):
        if len(parts) != 1 or row.lines:
            gap(part.x)
            if i == len(parts)-1 and i and part.end > end-2:
                tab(end, right=True)
            elif part.x-pos > 6:
                tab(part.x)
            elif i and part.x-pos > 1:
                p.add_run(" ").font.size = Pt(part.size)
        if part.image is not None:
            p.add_run().add_picture(part.image, width=Pt(part.end-part.x), height=Pt(part.size))
        else:
            run = p.add_run(part.text)
            run.font.name = "Times New Roman"
            run.font.size = Pt(part.size)
            run.bold, run.italic = part.bold, part.italic
            if any(start <= part.x + 1 and stop >= part.end - 1 for start, stop in row.lines):
                run.underline = True
        pos = part.end
    gap(end)


def append_form(doc, path, index):
    """Append one printed sheet as native GOSTForm paragraphs. Index is zero-based."""
    section = doc.sections[-1]
    left = section.left_margin.pt
    width = section.page_width.pt - left - section.right_margin.pt
    top = section.top_margin.pt
    bottom = section.page_height.pt - section.bottom_margin.pt
    if index < 0:
        raise ValueError("Номер листа бланка должен быть неотрицательным.")
    with pdfium.PdfDocument(path) as source, closing(source[index]) as page:
        rows = _rows(page, bottom)
    # A single line in Word includes the font's ascender and descender.
    # Preserve the measured gaps when possible, leaving allowance for the footer.
    cursor = top
    for i, row in enumerate(rows):
        p = doc.add_paragraph(style="GOSTForm")
        fmt = p.paragraph_format
        fmt.first_line_indent = Pt(0)
        fmt.space_after = Pt(0)
        fmt.line_spacing = 1.0
        fmt.widow_control = False
        fmt.page_break_before = bool(index and not i)
        fmt.keep_with_next = False
        fmt.keep_together = False
        # Image baselines coincide with the bottom edge. The row still
        # reserves room for the line descender in Writer.
        height = max((s.size * 1.15 if not s.image else s.size+3 for s in row.parts), default=11.5)
        ascent = max((s.size if s.image else .91*s.size for s in row.parts), default=9)
        before = max(0, min(row.baseline, bottom-28) - ascent - cursor)
        fmt.space_before = Pt(before)
        cursor += height + before
        _fill(p, row, left, width)
