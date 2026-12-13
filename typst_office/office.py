"""Export a PDF to an Office facsimile, editable text layers or a Word text draft."""
from __future__ import annotations

import ctypes
import io
import math
import re
from dataclasses import dataclass, field
from pathlib import Path
import warnings

import pypdfium2 as pdfium
import pypdfium2.raw as pdf
from docx import Document
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from docx.text.paragraph import Paragraph
from lxml import etree as xml
from pypdf import PdfReader
from pptx import Presentation
from pptx.dml.color import RGBColor as PptRGB
from pptx.enum.text import MSO_AUTO_SIZE, MSO_ANCHOR
from pptx.util import Pt as PptPt

from .odt import Odt
from .metadata import finalize, from_pdf, drop_template_preview
from .language import page_languages


@dataclass(frozen=True)
class Style:
    face: str
    size: float
    bold: bool
    italic: bool
    rgb: tuple[int, int, int]
    language: str = ""


@dataclass
class Line:
    x: float
    y: float  # Baseline from top of page, in PDF points.
    right: float
    runs: list[tuple[str, Style]] = field(default_factory=list)
    gaps: tuple[int, ...] = ()

    @property
    def size(self):
        return max(s.size for _, s in self.runs)

    def append(self, text, style):
        if self.runs and self.runs[-1][1] == style:
            self.runs[-1] = self.runs[-1][0] + text, style
        else:
            self.runs.append((text, style))


def _word_gaps(text_page, left, top):
    """Measure per-space justification in PDF points before hiding the text."""
    gaps = {}
    for i in range(1, text_page.count_chars() - 1):
        if pdf.FPDFText_GetUnicode(text_page, i) not in (32, 160):
            continue
        x, y = ctypes.c_double(), ctypes.c_double()
        if not pdf.FPDFText_GetCharOrigin(text_page, i, x, y):
            continue
        try:
            prev = text_page.get_charbox(i - 1, loose=True)
            space = text_page.get_charbox(i, loose=True)
            following = text_page.get_charbox(i + 1, loose=True)
        except pdfium.PdfiumError:
            continue
        advance = following[0] - prev[2]
        if advance > 0:
            gaps.setdefault(round(top - y.value, 1), []).append(
                (x.value - left, advance, space[2] - space[0]))
    return gaps


def _match_gaps(line, gaps):
    # Some PDFs encode a gap through positioning only. Do not guess unless
    # every space has a counterpart and its width is credible for this font.
    widths = [(span, nominal) for x, span, nominal in gaps if line.x <= x < line.right]
    if len(widths) != sum(t.count(" ") for t, _ in line.runs):
        return ()
    result = []
    for span, nominal in widths:
        if nominal < .1 and "times" in line.runs[0][1].face.lower():
            nominal = line.size / 4
        delta = span - nominal
        result.append(round(delta * 20) if nominal > 0 and .3 <= abs(delta) < line.size else 0)
    return tuple(result) if any(result) else ()


def _extract(page, *, flow=False, word=False, languages=None):
    """Deactivate only the glyphs actually replaced. Source bytes are never saved."""
    spans = []
    skipped = 0
    left, bottom, right, top = page.get_bbox()
    if page.get_rotation():
        return [], 1
    text_page = page.get_textpage()
    try:
        # Keep transformed Form XObjects, mathematical fonts and clipping text in
        # the bitmap. Converting their coordinates to ordinary runs loses meaning.
        active = []
        gaps = _word_gaps(text_page, left, top) if word and not flow else {}
        for obj in page.get_objects(filter=[pdf.FPDF_PAGEOBJ_TEXT], textpage=text_page):
            a, b, c, d, x, y = obj.get_matrix().get()
            font = obj.get_font()
            face = font.get_family_name() or font.get_base_name().split("+")[-1]
            # Typst's bundled Libertinus face can surface as a PostScript
            # identifier. Office needs a family name, with weight on the run.
            if re.fullmatch(r"LibertinusSerif-(?:Regular|Bold|Italic|BoldItalic|Semibold|SemiboldItalic)", face):
                face = "Libertinus Serif"
            name = font.get_base_name().lower()
            size = round(obj.get_font_size() * d, 2)
            rgba = [ctypes.c_uint() for _ in range(4)]
            ok = pdf.FPDFPageObj_GetFillColor(obj, *rgba)
            if (obj.level or abs(b) > .001 or abs(c) > .001 or a <= 0 or d <= 0 or
                    abs(a - d) > .02 * d or not 1 <= size <= 400 or not ok or
                    rgba[3].value != 255 or pdf.FPDFTextObj_GetTextRenderMode(obj) != 0
                    or not (left - .1 <= x < right and bottom < y <= top + .1)
                    or ("math" in name and not flow)):
                skipped += 1
                continue
            # PDFium exposes some discretionary hyphens as STX.
            text = obj.extract().replace("\x02", "\u00ad")
            if not flow:
                text = text.replace("\u00ad", "-")
            if not text.strip():
                continue
            if re.search(r"[\x00-\x08\x0b-\x1f\ufffd\ufffe\uffff]", text):
                skipped += 1
                continue
            if "math" in name:
                face = "Cambria Math"
            lang = (languages or {}).get(pdf.FPDFPageObj_GetMarkedContentID(obj), "")
            style = Style(face, size, font.get_weight() >= 600 or "bold" in name,
                          "italic" in name or "oblique" in name, tuple(v.value for v in rgba[:3]), lang)
            # A substituted family (e.g. Chrom Fixed OTF) can hide a PDF
            # BaseFont of Courier. Keep the same spacing policy on headless hosts.
            mono = any(mark in name or mark in face.lower() for mark in ("mono", "courier"))
            spans.append((top - y, x - left, obj.get_bounds()[2] - left, text, style, mono))
            active.append(obj)
        if not flow:
            for obj in active:
                if not pdf.FPDFPageObj_SetIsActive(obj, False):
                    raise ValueError("PDFium could not separate the text from the background")
    finally:
        text_page.close()

    # Build runs by baseline. Keep wide spaces between columns, labels and
    # table cells as geometric gaps, avoiding a single textbox across columns.
    lines = []
    for y, x, end, text, style, mono in sorted(spans, key=lambda span: (round(span[0], 1), span[1])):
        current = lines[-1] if lines else None
        gap = x - current.right if current else 0
        # Trailing punctuation can leave a wide ink gap in a monospace
        # font. A normal code-space after a comma is still the same textbox.
        limit = (1.2 if mono else .8) * style.size
        if not current or abs(current.y - y) > .1 or gap > limit or gap < -style.size:
            current = Line(x, y, end)
            lines.append(current)
        else:
            prior = current.runs[-1][0]
            if prior.endswith(" ") and text.startswith(" "):
                text = text[1:]
            if (gap > .18 * style.size and not prior[-1].isspace() and not text[0].isspace()
                    and text[0] not in ".,:;)]»"):
                text = " " + text
        current.append(text, style)
        current.right = max(current.right, end)
    for line in lines:
        text, style = line.runs[-1]
        line.runs[-1] = text.rstrip(), style
        if gaps:
            line.gaps = _match_gaps(line, gaps.get(round(line.y, 1), ()))
    return lines, skipped


def _edge(points, dpi, *, ppt=False):
    """Prefer the nearest supported length with an unchanged pixel count."""
    # Writer stores twentieths of a point. Impress and LO's PDF writer use
    # hundredths of a millimetre. On a pixel boundary rounding up adds a
    # whole column or row, e.g. 960 pt -> 960.009449 pt -> 1921 px at 144 dpi.
    # LO may still snap DOCX dimensions to standard paper sizes at import.
    units = 2540 / 72 if ppt else 20
    scale = dpi / 72
    wanted = math.ceil(points * scale)
    base = round(points * units)
    for step in (0, -1, 1, -2, 2):
        candidate = (base + step) / units
        printed = round(candidate * 2540 / 72) * 72 / 2540
        if candidate > 0 and math.ceil(printed * scale) == wanted:
            return candidate
    return points


def _render(page, dpi, unit=1):
    w, h = page.get_size()
    scale = dpi * unit / 72
    if not all(math.isfinite(x) and x > 0 for x in (w, h, scale)):
        raise ValueError("Invalid page size, DPI or UserUnit")
    if math.ceil(w * scale) * math.ceil(h * scale) > 65_000_000:
        raise ValueError("Page too large to rasterize safely. Use a smaller DPI.")
    bitmap = page.render(scale=scale, rev_byteorder=True, draw_annots=True)
    try:
        stream = io.BytesIO()
        bitmap.to_pil().save(stream, format="PNG")
        stream.seek(0)
        return stream
    finally:
        bitmap.close()


def _font(run, style, *, ppt=False, scale=1):
    f = run.font
    f.name = style.face
    f.bold, f.italic = style.bold, style.italic
    f.size = (PptPt if ppt else Pt)(style.size * scale)
    f.color.rgb = (PptRGB if ppt else RGBColor)(*style.rgb)
    if style.language:
        props = run._r.get_or_add_rPr()
        if ppt:
            props.set("lang", style.language)
        else:
            lang = OxmlElement("w:lang")
            lang.set(qn("w:val"), style.language)
            props.append(lang)


def _paragraph(p, height):
    pf = p.paragraph_format
    pf.space_before = pf.space_after = Pt(0)
    pf.line_spacing = Pt(height)
    pf.widow_control = False


def _backdrop(p, image, width, height, guard):
    # A floating anchor, not an inline picture, avoids an extra blank page
    # when the image fills the sheet. No relationship to external files.
    inline = p.add_run().add_picture(image, width=Pt(width - 2 * guard), height=Pt(height - 2 * guard))._inline
    inline.tag = qn("wp:anchor")
    inline.attrib.update(dict(distT="0", distB="0", distL="0", distR="0",
                              simplePos="0", relativeHeight="0", behindDoc="1",
                              locked="0", layoutInCell="1", allowOverlap="1"))
    pos = OxmlElement("wp:simplePos")
    pos.attrib.update(dict(x="0", y="0"))
    inline.insert(0, pos)
    for idx, axis in enumerate(("H", "V"), 1):
        pos = OxmlElement("wp:position" + axis)
        pos.set("relativeFrom", "page")
        offset = OxmlElement("wp:posOffset")
        offset.text = str(int(Pt(guard)))
        pos.append(offset)
        inline.insert(idx, pos)
    inline.insert(4, OxmlElement("wp:wrapNone"))


def _word_box(anchor, item, width, serial):
    # Word's legacy text-frame representation also opens in LibreOffice.
    # It stores ordinary w:p/w:r/w:t text, not an OCR string over a scan.
    ns = "urn:schemas-microsoft-com:vml"
    size = item.size
    x = max(0, item.x)
    y = max(0, item.y - .96 * size)
    w = min(width - x, item.right - x + max(size, .1 * (item.right - x)))
    wrap = OxmlElement("w:pict")
    shape = xml.SubElement(wrap, "{%s}rect" % ns, nsmap={"v": ns})
    shape.attrib.update(dict(id=f"pdftext{serial}", filled="f", stroked="f",
        style=(f"position:absolute;margin-left:{x:.3f}pt;margin-top:{y:.3f}pt;"
               f"width:{w:.3f}pt;height:{size * 1.4:.3f}pt;z-index:{serial};"
               "mso-position-horizontal-relative:page;mso-position-vertical-relative:page;")))
    tb = xml.SubElement(shape, "{%s}textbox" % ns, inset="0,0,0,0",
                        style="mso-fit-shape-to-text:f")
    content = OxmlElement("w:txbxContent")
    tb.append(content)
    node = OxmlElement("w:p")
    content.append(node)
    p = Paragraph(node, anchor)
    _paragraph(p, 1.2 * size)
    adjustments = iter(item.gaps)
    for text, style in item.runs:
        fragments = re.split("( )", text) if item.gaps else [text]
        for fragment in filter(None, fragments):
            run = p.add_run(fragment)
            _font(run, style)
            extra = next(adjustments, 0) if fragment == " " else 0
            if extra:
                # A word-space is a styled run, not repeated literal spaces.
                node = OxmlElement("w:spacing")
                node.set(qn("w:val"), str(extra))
                run._r.get_or_add_rPr().insert_element_before(node, "w:sz", "w:szCs", "w:highlight")
    anchor.add_run()._r.append(wrap)


def _flow(doc, lines):
    # Join continuation lines within a source page. This is a linear text
    # draft: complex equations and tables need separate reconstruction.
    previous = None
    for line in lines:
        size = line.size
        first = line.runs[0][1]
        gap = line.y - previous.y if previous else 0
        last = previous.runs[-1] if previous else None
        same = (previous and .85 * size < gap < 1.7 * size and last[1] == first
                and -3 * size < line.x - previous.x < .5 * size
                and previous.right - previous.x > 12 * size and not first.bold
                and "mono" not in first.face.lower() and "courier" not in first.face.lower()
                and not last[0].rstrip().endswith((".", "!", "?", ":", ";")))
        if not same:
            p = doc.add_paragraph()
            _paragraph(p, max(10, size * 1.4))
            p.paragraph_format.space_after = Pt(4)
        elif last[0].endswith("\u00ad"):
            p.runs[-1].text = p.runs[-1].text[:-1]
        elif not last[0].endswith("-"):
            p.add_run(" ")
        for text, style in line.runs:
            _font(p.add_run(text), style)
        previous = line


def _word(doc, w, h, image, lines, flow, index, guard):
    page_break = bool(index)
    s = doc.sections[-1]
    if index and (s.page_width.twips, s.page_height.twips) != (Pt(w).twips, Pt(h).twips):
        s = doc.add_section(WD_SECTION.NEW_PAGE)
        page_break = False
    s.page_width, s.page_height = Pt(w), Pt(h)
    s.top_margin = s.left_margin = s.right_margin = s.bottom_margin = Pt(30 if flow else 0)
    s.header_distance = s.footer_distance = Pt(0)
    if flow and lines:
        start = len(doc.paragraphs)
        _flow(doc, lines)
        doc.paragraphs[start].paragraph_format.page_break_before = page_break
    else:
        p = doc.add_paragraph()
        _paragraph(p, 1)
        p.paragraph_format.page_break_before = page_break
        _backdrop(p, image, w, h, guard)
        for i, line in enumerate(lines, 1):
            _word_box(p, line, w, index * 100000 + i)


def _blocks(lines):
    """Match continuations independently in each column, retaining reading order."""
    blocks, pending = [], []
    for line in lines:
        # Column neighbours are interleaved by baseline. Keep candidates only
        # while the next line could still have the same size and spacing.
        pending = [block for block in pending if line.y - block[-1].y <= 1.6 * block[-1].size]
        candidates = []
        for block in pending:
            first, prev = block[0], block[-1]
            if (prev.size != line.size or line.y - prev.y < .9 * line.size
                    or prev.runs[0][1] != line.runs[0][1]):
                continue
            aligned = abs(first.x - line.x) <= .5
            centered = abs(first.x + first.right - line.x - line.right) <= .25 * line.size
            if aligned or centered:
                candidates.append(block)
        if len(candidates) == 1:
            candidates[0].append(line)
        else:
            block = [line]
            blocks.append(block)
            pending.append(block)
    yield from blocks


def _slide(deck, w, h, image, lines, index, guard):
    if not index:
        # PowerPoint enforces a slide size between one and 56 inches.
        factor = min(4032 / max(w, h), max(1, 72 / min(w, h)))
        deck.slide_width = PptPt(max(72, w * factor))
        deck.slide_height = PptPt(max(72, h * factor))
    width, height = deck.slide_width.pt, deck.slide_height.pt
    if guard and (abs(width - w) > .001 or abs(height - h) > .001):
        warnings.warn(f"Page {index + 1}: PPTX uses a single slide size. This page will be scaled "
                      "to fit. Use ODT for mixed page sizes.", stacklevel=3)
    scale = min(width / w, height / h)
    dx, dy = (width - w * scale) / 2, (height - h * scale) / 2
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    slide.shapes.add_picture(image, PptPt(dx + guard), PptPt(dy + guard),
                             PptPt(w * scale - 2 * guard), PptPt(h * scale - 2 * guard))
    for block in _blocks(lines):
        first = block[0]
        size = first.size
        left = min(line.x for line in block)
        x, y = dx + scale * left, dy + scale * (first.y - size)
        span = min(width - x, (max(l.right for l in block) - left + size) * scale)
        extent = (block[-1].y - first.y + 1.35 * size) * scale
        shape = slide.shapes.add_textbox(PptPt(x), PptPt(max(0, y)), PptPt(span), PptPt(extent))
        frame = shape.text_frame
        frame.auto_size = MSO_AUTO_SIZE.NONE
        frame.margin_left = frame.margin_top = frame.margin_right = frame.margin_bottom = 0
        frame.word_wrap = False
        frame.vertical_anchor = MSO_ANCHOR.TOP
        for i, line in enumerate(block):
            p = frame.add_paragraph() if i else frame.paragraphs[0]
            p.space_before = p.space_after = PptPt(0)
            # Centered captions can have different left edges. Give each
            # paragraph its original offset without inserting spacer text.
            if line.x > left:
                p._p.get_or_add_pPr().set("marL", str(int(PptPt((line.x - left) * scale))))
            step = line.y - block[i-1].y if i else 1.2 * size
            p.line_spacing = PptPt(step * scale)
            for text, style in line.runs:
                run = p.add_run()
                run.text = text
                _font(run, style, ppt=True, scale=scale)


def convert(src: Path, dest: Path, mode: str, dpi: int, *, diagnostics=None):
    """Convert to .docx, .odt or .pptx. Does not launch Office, execute macros or use OCR."""
    src, dest = Path(src), Path(dest)
    kind = dest.suffix.lower()
    formats = {".docx": Document, ".odt": Odt, ".pptx": Presentation}
    if kind not in formats:
        raise ValueError("Expected a .pptx, .docx or .odt destination")
    if kind == ".odt" and mode != "faithful":
        raise ValueError("ODT supports faithful mode only")
    if mode not in ("editable", "faithful", "flow") or (mode == "flow" and kind != ".docx"):
        raise ValueError("Modes: faithful, editable or flow (Word only)")
    if dpi <= 0:
        raise ValueError("DPI must be positive")
    office = formats[kind]()
    with src.open("rb") as stream, pdfium.PdfDocument(src) as doc:
        reader = PdfReader(stream)
        meta = from_pdf(reader)
        languages = page_languages(reader) if mode != "faithful" else None
        if mode == "faithful":
            doc.init_forms()
        if not len(doc):
            raise ValueError("Empty PDF")
        for idx in range(len(doc)):
            page = doc[idx]
            try:
                lines, skipped = ([], 0) if mode == "faithful" else _extract(
                    page, flow=mode == "flow", word=kind == ".docx", languages=languages[idx])
                if mode != "faithful" and (not lines or skipped):
                    if diagnostics is not None:
                        diagnostics.append({"page": idx+1, "editable_lines": len(lines), "on_background": skipped})
                    else:
                        warnings.warn(f"Page {idx+1}: {len(lines)} editable lines, {skipped} unsupported text objects. "
                                      "Review the result.", stacklevel=2)
                w, h = page.get_size()
                guard, unit = 0, 1
                if mode == "faithful" or kind == ".pptx":
                    if mode == "faithful":
                        unit = float(reader.pages[idx].user_unit)
                    w, h = (_edge(x * unit, dpi, ppt=kind == ".pptx") for x in (w, h))
                    # An edge at 0 can shift outside the sheet by 0.05 pt in
                    # LO and trigger resampling in PDFium. Keep each boundary
                    # inside its outermost pixel even after this conversion.
                    guard = min(.15, 36 / dpi, min(w, h) / 8)
                image = None if mode == "flow" and lines else _render(page, dpi, unit)
                if kind == ".docx":
                    _word(office, w, h, image, lines, mode == "flow", idx, guard)
                elif kind == ".odt":
                    office.add_page(image, w, h, guard)
                else:
                    _slide(office, w, h, image, lines, idx, guard)
            finally:
                page.close()
    if kind != ".odt":
        drop_template_preview(office)
    office.save(dest)
    return finalize(dest, meta)
