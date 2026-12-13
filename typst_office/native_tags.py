"""Read logical blocks from a tagged Typst PDF, without estimating paragraphs from line gaps."""
from __future__ import annotations

from collections import defaultdict
from contextlib import closing
from dataclasses import dataclass, field
from functools import cached_property
from io import BytesIO
from pathlib import Path
import re
from urllib.parse import urlsplit

from pypdf import PdfReader
import pypdfium2 as pdfium
import pypdfium2.raw as raw

from .language import page_languages
from .metadata import from_pdf


@dataclass
class Piece:
    page: int
    box: tuple
    text: str
    language: str | None = None


@dataclass
class Node:
    kind: str
    children: list = field(default_factory=list)
    target: str | tuple | None = None
    attrs: dict = field(default_factory=dict)
    alt: str = ""

    def walk(self, *tags):
        if self.kind in tags:
            yield self
        for child in self.children:
            if isinstance(child, Node):
                yield from child.walk(*tags)

    @cached_property
    def pieces(self):
        return [s for child in self.children
                for s in ([child] if isinstance(child, Piece) else child.pieces)]

    @cached_property
    def page(self):
        return min((p.page for p in self.pieces), default=-1)

    @cached_property
    def top(self):
        return max((p.box[3] for p in self.pieces if p.page == self.page), default=0)

    @cached_property
    def text(self):
        return combine(self.pieces).strip()


def combine(spans):
    return "".join(text for text, _ in text_runs(spans))


def text_runs(spans):
    """PDFium codes a discretionary line-end hyphen as STX. Keep lexical hyphens."""
    result = []
    last = None
    joined = False
    language = None
    for span in spans:
        text = span.text
        if not text:
            continue
        if text in ("\x02", "\xad"):
            joined = True
            continue
        text = text.replace("\x02", "-").replace("\xad", "")
        if re.search(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", text):
            raise ValueError(f"Недоступен текст фрагмента на с. {span.page + 1}.")
        if not text:
            continue
        if last and not joined:
            wrap = span.page != last.page or span.box[3] < last.box[1]
            gap = span.box[0] - last.box[2]
            if ((wrap or gap > 2.8) and not result[-1].endswith((" ", "-", "(", "[", "«", "/"))
                    and text[0] not in " .,;:!?»])%"):
                text = " " + text
        # Resolve line wraps before splitting into languages, including adjacent
        # fragments that contain the same inter-word space on both sides.
        text = re.sub(r"[\s\u00a0]+", " ", text)
        if result and result[-1].endswith(" "):
            text = text.lstrip()
        last = span
        joined = False
        if not text:
            continue
        if result and span.language != language:
            yield "".join(result), language
            result.clear()
        language = span.language
        result.append(text)
    if result:
        yield "".join(result), language


class Tagged:
    def __init__(self, path: Path):
        pdf = PdfReader(path)
        root = pdf.trailer["/Root"].get("/StructTreeRoot")
        if not root or "typst" not in str((pdf.metadata or {}).get("/Creator", "")).lower():
            raise ValueError("Нужен PDF Typst с деревом структуры. Соберите его без --no-pdf-tags.")
        self.metadata = from_pdf(pdf)
        languages = page_languages(pdf)
        self.path = path
        self.pages = {page.indirect_reference.idnum: n for n, page in enumerate(pdf.pages)}
        self.names = pdf.named_destinations
        self.sizes, self.art = [], defaultdict(list)
        self.data = defaultdict(list)
        with pdfium.PdfDocument(path) as source:
            for n in range(len(source)):
                with closing(source[n]) as page, closing(page.get_textpage()) as text:
                    if page.get_rotation() or float(pdf.pages[n].user_unit) != 1:
                        raise ValueError("Поворот или нестандартный масштаб страницы не поддерживается.")
                    w, h = page.get_size()
                    if abs(w - 595.28) > .3 or abs(h - 841.89) > .3:
                        raise ValueError(f"С. {n+1}. Для профиля записки нужен книжный лист A4.")
                    self.sizes.append((w, h))
                    for obj in page.get_objects(max_depth=1):
                        mcid = raw.FPDFPageObj_GetMarkedContentID(obj)
                        box = obj.get_bounds()
                        value = ""
                        if obj.type == raw.FPDF_PAGEOBJ_TEXT:
                            obj.textpage = text
                            value = obj.extract()
                        elif mcid < 0:
                            self.art[n].append(box)
                        if mcid >= 0:
                            self.data[(n, mcid)].append(Piece(n, box, value, languages[n].get(mcid)))
        trees = self._children(root.get_object()["/K"], None, set())
        if len(trees) != 1 or trees[0].kind != "Document":
            raise ValueError("Нужен корневой элемент Document.")
        self.blocks = trees[0].children

    def _children(self, kids, page, ancestors):
        out = []
        for ref in kids if isinstance(kids, list) else [kids]:
            obj = ref.get_object()
            if isinstance(obj, int):
                out.extend(self.data[(page, int(obj))])
                continue
            n = self.pages[obj.raw_get("/Pg").idnum] if "/Pg" in obj else page
            if "/MCID" in obj:
                out.extend(self.data[(n, obj["/MCID"])])
                continue
            if "/Obj" in obj:
                annotation = obj["/Obj"]
                if "/Dest" in annotation:
                    dst = annotation["/Dest"]
                    if isinstance(dst, str) and dst in self.names:
                        dst = self.names[dst].dest_array
                    if isinstance(dst, list) and len(dst) > 3 and dst[3] is not None:
                        out.append(Node("Target", target=(self.pages[dst[0].idnum], float(dst[3]))))
                elif "/A" in annotation:
                    uri = str(annotation["/A"].get("/URI", ""))
                    if urlsplit(uri).scheme in {"https", "http", "mailto"}:
                        out.append(Node("Target", target=uri))
                continue
            if id(obj) in ancestors or len(ancestors) > 96:
                raise ValueError("Некорректное дерево структуры PDF.")
            attrs = {}
            attr = obj.get("/A", [])
            for member in attr if isinstance(attr, list) else [attr]:
                val = member.get_object()
                if isinstance(val, dict):
                    attrs.update(val)
            tag = Node(str(obj["/S"]).lstrip("/"), attrs=attrs, alt=str(obj.get("/Alt", "")))
            tag.children = self._children(obj.get("/K", []), n, ancestors | {id(obj)})
            if tag.kind == "Link":
                tag.target = next((t.target for t in tag.walk("Target")), None)
            out.append(tag)
        return out

    def picture(self, node, dpi=288):
        """Bounded crop for a single figure or unsupported equation only."""
        n = node.page
        boxes = [p.box for p in node.pieces]
        if n < 0 or any(p.page != n for p in node.pieces):
            raise ValueError("Не удалось определить область рисунка или формулы.")
        w, h = self.sizes[n]
        low, high = min(b[1] for b in boxes), max(b[3] for b in boxes)
        if node.kind == "Figure":
            boxes += [b for b in self.art[n] if b[1] >= low-6 and b[3] <= high+6]
        x, y = max(0, min(b[0] for b in boxes)-2), max(0, min(b[1] for b in boxes)-2)
        right, top = min(w, max(b[2] for b in boxes)+2), min(h, max(b[3] for b in boxes)+2)
        if (right - x) * (top - y) > w*h*.78:
            raise ValueError("Рисунок занимает почти весь лист. Вставьте оригинал отдельно.")
        image = BytesIO()
        with (pdfium.PdfDocument(self.path) as pdf, closing(pdf[n]) as page,
              closing(page.render(scale=dpi/72, crop=(x, y, w-right, h-top))) as bitmap):
            with bitmap.to_pil() as pil:
                pil.save(image, format="PNG")
        return image, min(right-x, 467.6)
