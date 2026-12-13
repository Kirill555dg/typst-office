"""Fail closed on changes outside the PDF catalogue's language and metadata."""
from __future__ import annotations

from collections import deque
from contextlib import closing
from hashlib import sha256
from itertools import zip_longest
from math import ceil
from pathlib import Path

import pypdfium2 as pdfium
from pypdf import PdfReader
from pypdf.generic import BooleanObject, IndirectObject, NullObject, StreamObject

from .diff_pdf import _check_size

_DPI = 144


def _graph(pdf):
    """Compare every reachable dictionary and stream, including nonvisual information.

    Number indirect objects on first encounter in a deterministic traversal.
    Handles cycles in tags, outlines and annotation backlinks. Repeated references
    must keep the same target, even for two visually identical pages.
    """
    # PowerPoint can put MediaBox on the parent and pypdf can materialize it
    # on the leaf. Compare effective attributes, with no rounding of coordinates.
    pages = {p.indirect_reference: p for p in pdf.pages}
    refs = {}
    queue = deque([{k: v for k, v in pdf.root_object.items() if k not in ("/Lang", "/Metadata")}])

    def visit(value):
        if isinstance(value, IndirectObject):
            if value not in refs:
                refs[value] = ("ref", len(refs))
                queue.append(pages[value] if value in pages else value.get_object())
            return refs[value]
        if isinstance(value, dict):
            items = tuple((key, visit(item)) for key, item in sorted(value.items()))
            if isinstance(value, StreamObject):
                return ("stream", items, sha256(value.get_data()).digest())
            return ("dict", items)
        if isinstance(value, list):
            return ("array", tuple(map(visit, value)))
        if isinstance(value, BooleanObject):
            return ("bool", value.value)
        if isinstance(value, NullObject):
            return ("null",)
        if isinstance(value, (int, float)):
            return ("number", value)
        if isinstance(value, (bytes, str)):
            return (type(value), value)
        raise ValueError("Невозможно сопоставить объекты PDF.")

    while queue:
        yield visit(queue.popleft())


def _raster(page, unit):
    scale = _DPI * unit / 72
    _check_size(*(ceil(edge * scale) for edge in page.get_size()))
    with closing(page.render(scale=scale, rev_byteorder=True, draw_annots=True)) as bitmap:
        with bitmap.to_pil() as image:
            return image.size, sha256(image.tobytes()).digest()


def _verify(before, after):
    src, dst = PdfReader(before), PdfReader(after)
    count = len(src.pages)
    if not count or len(dst.pages) != count:
        raise ValueError
    if any(a != b for a, b in zip_longest(_graph(src), _graph(dst))):
        raise ValueError
    with pdfium.PdfDocument(before) as left, pdfium.PdfDocument(after) as right:
        left.init_forms()
        right.init_forms()
        if len(left) != count or len(right) != count:
            raise ValueError
        for i in range(count):
            with closing(left[i]) as a, closing(right[i]) as b:
                if a.get_size() != b.get_size() or a.get_rotation() != b.get_rotation():
                    raise ValueError
                with closing(a.get_textpage()) as first, closing(b.get_textpage()) as second:
                    if first.get_text_bounded() != second.get_text_bounded():
                        raise ValueError
                if _raster(a, src.pages[i].user_unit) != _raster(b, dst.pages[i].user_unit):
                    raise ValueError
    return {"pages": count, "dpi": _DPI, "changed_pixels": 0, "geometry": "equal",
            "text": "equal", "annotations": "equal", "destinations": "equal",
            "outlines": "equal", "structure": "equal", "content_streams": "equal"}


def verify_integrity(before: Path, after: Path) -> dict:
    """Compare the raw editor output and the staged copy without logging document data."""
    try:
        return _verify(before, after)
    except Exception:
        raise ValueError("Не удалось подтвердить неизменность содержимого PDF.") from None
