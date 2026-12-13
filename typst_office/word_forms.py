"""Reconstruct editable form lines, or preserve complete initial sheets as pictures."""
from __future__ import annotations

from contextlib import closing
from dataclasses import dataclass, field
from io import BytesIO
from math import isclose, isfinite

from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.shared import Pt
import pypdfium2 as pdfium
import pypdfium2.raw as pdf
from pypdf import PdfReader

from .office import _backdrop, _render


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


def _image(obj):
    """Render only the image at native resolution, including its separate /SMask."""
    w, h = obj.get_px_size()
    if w * h > 65_000_000:
        raise ValueError("Изображение на бланке слишком велико.")
    # extract() loses soft masks, even when HasTransparency reports false.
    # A pixel-aligned matrix prevents rounding up a fractional display size.
    # Physical dimensions and placement are already recorded by _objects().
    original = obj.get_matrix()
    try:
        obj.set_matrix(pdfium.PdfMatrix(w, 0, 0, h, 0, 0))
        bitmap = obj.get_bitmap(render=True, scale_to_original=False)
    finally:
        obj.set_matrix(original)
    data = BytesIO()
    # PDFium owns the buffer. Its finalizer releases it after the last PIL view.
    with bitmap.to_pil() as image:
        image.save(data, format="PNG")
    data.seek(0)
    return data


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
                spans.append(_Fragment(x0-left, x1-left, top-y0, y1-y0, image=_image(obj)))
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
            shape = p.add_run().add_picture(part.image, width=Pt(part.end-part.x), height=Pt(part.size))
            # Writer supplies its own padding when the inline distances are absent.
            for side in "LRTB":
                shape._inline.set("dist" + side, "0")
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


def finish_forms(doc, count, *, fixed=False):
    """Keep the original automatic PAGE footer only in the following body section."""
    if not count:
        return
    main = doc.sections[-1]
    main.first_page_footer.is_linked_to_previous = True
    main.different_first_page_header_footer = False
    main.start_type = WD_SECTION.NEW_PAGE
    # Close on the actual last form paragraph. An extra paragraph from add_section()
    # can overflow onto an empty sheet and shift every following page number.
    props = main._sectPr.clone()
    for ref in props.xpath("w:headerReference|w:footerReference"):
        props.remove(ref)
    doc.paragraphs[-1]._p.set_sectPr(props)
    if fixed:
        section = doc.sections[-2]
        section.top_margin = section.bottom_margin = Pt(0)
        section.left_margin = section.right_margin = Pt(0)
        section.header_distance = section.footer_distance = Pt(0)


def append_fixed_forms(doc, path, count):
    """Place only the first A4 sheets as lossless images, without a second footer."""
    if not count:
        return
    section = doc.sections[-1]
    width, height = section.page_width.pt, section.page_height.pt
    dpi = 300
    with pdfium.PdfDocument(path) as source:
        if not 0 < count <= len(source):
            raise ValueError("Укажите фактическое число начальных листов бланков.")
        source.init_forms()
        for index in range(count):
            with closing(source[index]) as page:
                w, h = page.get_size()
                if abs(w - width) > .3 or abs(h - height) > .3:
                    raise ValueError(f"С. {index+1}. Для бланка нужен книжный лист A4.")
                image = _render(page, dpi=dpi)
            p = doc.add_paragraph(style="GOSTForm")
            fmt = p.paragraph_format
            fmt.line_spacing = Pt(1)
            fmt.widow_control = False
            fmt.page_break_before = bool(index)
            # Allow half a source pixel per edge, as in faithful conversion.
            # Otherwise Writer's twip rounding can shift the image by one pixel.
            _backdrop(p, image, width, height, guard=36 / dpi)
    finish_forms(doc, count, fixed=True)


def _has_sheet_image(page):
    # PDFium form bounds describe painted ink. The /BBox and transformation
    # instead give us the size of the imported PDF page including white margins.
    resources = page.get("/Resources")
    if not resources or "/XObject" not in resources.get_object():
        return False
    images = resources.get_object()["/XObject"]
    content = page.get_contents()
    if content is None:
        return False
    left, bottom, right, top = map(float, page.cropbox)
    matrix, stack = pdfium.PdfMatrix(), []
    for args, op in content.operations:
        if op == b"q":
            stack.append(matrix)
        elif op == b"Q" and stack:
            matrix = stack.pop()
        elif op == b"cm":
            matrix = pdfium.PdfMatrix(*map(float, args)).multiply(matrix)
        elif op == b"Do" and args[0] in images:
            obj = images[args[0]]
            transform = matrix
            if obj.get("/Subtype") == "/Image":
                box = (0, 0, 1, 1)
            elif obj.get("/Subtype") == "/Form" and "/BBox" in obj:
                box = obj["/BBox"]
                if "/Matrix" in obj:
                    transform = pdfium.PdfMatrix(*map(float, obj["/Matrix"])).multiply(matrix)
            else:
                continue
            x0, y0, x1, y1 = transform.on_rect(*map(float, box))
            # The 90% heuristic includes an A4 form inset by 5 mm but excludes
            # small emblems, stamps and other incidental illustrations.
            if (min(right, x1) - max(left, x0) >= .9 * (right - left)
                    and min(top, y1) - max(bottom, y0) >= .9 * (top - bottom)):
                return True
    return False


def suggest_fixed(path, count):
    """Prefer a whole-sheet copy if any requested form includes an imported page."""
    if not count:
        return False
    with open(path, "rb") as stream:
        reader = PdfReader(stream)
        if not 0 < count <= len(reader.pages):
            raise ValueError("Укажите фактическое число начальных листов бланков.")
        return any(_has_sheet_image(reader.pages[i]) for i in range(count))
