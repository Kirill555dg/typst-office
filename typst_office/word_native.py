"""Semantic Word export for tagged A4 reports compiled from Typst sources."""
from __future__ import annotations

from collections import defaultdict
from pathlib import Path
import re

from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.opc.constants import CONTENT_TYPE, RELATIONSHIP_TYPE
from docx.opc.part import XmlPart
from docx.opc.packuri import PackURI
from docx.oxml.ns import qn
from docx.shared import Mm, Pt

from .native_tags import Tagged, Node, Piece, combine
from .word_forms import append_form
from .word_layout import create, element, field
from .word_math import omml
from .word_check import check_docx


def _link(p, label, target):
    if not target:
        return p.add_run(label)
    node = element("hyperlink")
    if isinstance(target, str):
        rid = p.part.relate_to(target, RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
        node.set(qn("r:id"), rid)
    else:
        node.set(qn("w:anchor"), f"part{target[0]}")
    node.append(p.add_run(label)._r)
    p._p.append(node)


def _bookmark(p, i):
    p._p.insert(1 if p._p.pPr is not None else 0, element("bookmarkStart", id=i, name=f"part{i}"))
    p._p.append(element("bookmarkEnd", id=i))


def _grid(doc, widths, border):
    t = doc.add_table(rows=0, cols=len(widths))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    if border:
        t.style = "Table Grid"
    margins = element("tblCellMar")
    for side in ("left", "right"):
        margins.append(element(side, w=34, type="dxa"))
    t._tbl.tblPr.insert_element_before(margins, "w:tblLook")
    for column, width in zip(t.columns, widths):
        column.width = Mm(width)
    return t


def _row(t, values, *, header=False, terms=False):
    row = t.add_row()
    props = row._tr.get_or_add_trPr()
    props.append(element("cantSplit"))
    if header:
        props.append(element("tblHeader"))
    for j, (cell, text) in enumerate(zip(row.cells, values, strict=True)):
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP if terms else WD_CELL_VERTICAL_ALIGNMENT.CENTER
        p = cell.paragraphs[0]
        p.style = "GOSTTerm" if terms else "GOSTCell"
        if header:
            p.alignment = Align.CENTER
        if terms and j == 1:
            p.paragraph_format.left_indent = Mm(6)
            p.paragraph_format.first_line_indent = Mm(-6)
            p.paragraph_format.tab_stops.add_tab_stop(Mm(6))
            text = re.sub(r"^—\s*", "—\t", text)
        p.add_run(text)


class _Report:
    def __init__(self, path, equations, form_pages, breaks):
        self.breaks = {k: set(v) for k, v in (breaks or {}).items()}
        self.source = Tagged(path)
        if not 0 <= form_pages < len(self.source.sizes):
            raise ValueError("Укажите фактическое число начальных листов бланков.")
        self.doc = create(form_pages > 0)
        self.warnings = []
        self.equations = {}
        self.notes = None
        self.targets = defaultdict(list)
        self.blocks = []
        for i in range(form_pages):
            append_form(self.doc, path, i)
        if form_pages:
            self.warnings.append("Бланки восстановлены по печатным строкам. Для сдачи сверить с формой вуза.")
        formulae = []
        for block in self.source.blocks:
            if not isinstance(block, Node):
                raise ValueError("Текст вне структурного блока Typst.")
            if block.page < 0:
                if block.kind == "Figure":
                    raise ValueError("Не удалось извлечь иллюстрацию.")
                continue
            if block.page < form_pages:
                if any(x.page >= form_pages for x in block.pieces):
                    raise ValueError("Граница бланка разрезает структурный элемент.")
                continue
            idx = len(self.blocks)
            self.blocks.append(block)
            self.targets[block.page].append((idx, block))
            formulae.extend(block.walk("Formula"))
        if not form_pages and self.blocks and self.blocks[0].kind != "H1":
            self.warnings.append("Титул не указан. Если в начале есть бланки, укажите --form-pages.")
        if not self.blocks:
            raise ValueError("В документе нет основного текста.")
        if len(formulae) != len(equations):
            raise ValueError("Число формул в структуре PDF и исходнике различается.")
        for item, eq in zip(formulae, equations):
            if bool(eq.get("block", False)) != (item.attrs.get("/Placement") == "/Block"):
                raise ValueError("Нарушен порядок формул между исходником и PDF.")
            self.equations[id(item)] = omml(eq)

    def target(self, node):
        if not isinstance(node.target, tuple):
            return node.target
        page, y = node.target
        if page not in self.targets:
            self.warnings.append(f"Переход к с. {page + 1} доступен только в PDF.")
            return None
        idx, _ = min(self.targets[page], key=lambda pair: abs(pair[1].top + 8 - y))
        return (idx,)

    def math(self, p, obj):
        expr = self.equations[id(obj)]
        if expr is None:
            self.picture(p, obj)
            self.warnings.append(f"С. {obj.page+1}. Неподдержанная формула вставлена отдельным изображением.")
            return
        block = obj.attrs.get("/Placement") == "/Block"
        if block:
            stops = p.paragraph_format.tab_stops
            stops.add_tab_stop(Mm(82.5), WD_TAB_ALIGNMENT.CENTER)
            stops.add_tab_stop(Mm(164.8), WD_TAB_ALIGNMENT.RIGHT)
            p.add_run("\t")
        p._p.append(expr)
        if block:
            end = re.search(r"\((?:[А-ЯЁ]\.)?\d+\)$", obj.text.replace(" ", ""))
            if end:
                p.add_run("\t" + end[0])

    def picture(self, p, obj):
        image, width = self.source.picture(obj)
        shape = p.add_run().add_picture(image, width=Pt(min(width, 359) if obj.kind == "Figure" else width))
        if obj.alt:
            shape._inline.docPr.set("descr", obj.alt)

    def footnote(self, p, note):
        if self.notes is None:
            self.notes = element("footnotes")
            part = XmlPart(PackURI("/word/footnotes.xml"), CONTENT_TYPE.WML_FOOTNOTES,
                           self.notes, self.doc.part.package)
            self.doc.part.relate_to(part, RELATIONSHIP_TYPE.FOOTNOTES)
            for i, kind in ((-1, "separator"), (0, "continuationSeparator")):
                n = element("footnote", type=kind, id=i)
                self.notes.append(n)
                para, run = element("p"), element("r")
                n.append(para)
                para.append(run)
                run.append(element(kind))
        index = len(self.notes) - 1
        ref = p.add_run()
        ref.font.superscript = True
        ref._r.append(element("footnoteReference", id=index))
        node = element("footnote", id=index)
        self.notes.append(node)
        para = self.doc.add_paragraph(style="GOSTFootnote")
        run = para.add_run()
        run.font.superscript = True
        run._r.append(element("footnoteRef"))
        para.add_run(" " + re.sub(r"^\d+\s*", "", note.text))
        node.append(para._p)

    def inline(self, p, block):
        last = ""
        waiting = []
        def emit(text, node=None):
            nonlocal last
            value = text.strip()
            if not value:
                return
            if (last and (last[-1].isspace() or text[0].isspace()
                         or (last[-1].isalnum() and value[0].isalnum()))
                    and value[0] not in ".,:;)]?!»" and last[-1] not in "([«"):
                p.add_run(" ")
            if node and node.kind == "Formula":
                self.math(p, node)
            elif node and node.kind == "Link":
                if isinstance(node.target, str) and value.replace(" ", "") == node.target:
                    value = node.target
                _link(p, value, self.target(node))
            else:
                p.add_run(value)
            last = text
        for child in block.children:
            if isinstance(child, Piece):
                waiting.append(child)
            elif child.kind in ("Link", "Formula", "Note", "Lbl"):
                emit(combine(waiting))
                waiting.clear()
                if child.kind == "Note":
                    self.footnote(p, child)
                elif child.kind != "Lbl":
                    emit(combine(child.pieces), child)
            else:
                waiting.extend(child.pieces)
        emit(combine(waiting))

    def outline(self, block):
        label, number = block.children
        p = self.doc.add_paragraph(style="GOSTOutline")
        pf = p.paragraph_format
        pf.tab_stops.add_tab_stop(Mm(164.7), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
        pf.left_indent = Pt(max(0, label.pieces[0].box[0] - 86))
        pf.keep_together = True
        target = self.target(next(number.walk("Link")))
        _link(p, label.text.rstrip(". "), target)
        p.add_run("\t")
        if target:
            field(p, f"PAGEREF part{target[0]} \\h", number.text)
        else:
            p.add_run(number.text)
        return p

    def table(self, block):
        rows = list(block.walk("TR"))
        if not rows:
            raise ValueError("Пустая таблица.")
        data = [[c.text for c in row.children] for row in rows]
        if any(c.attrs.get("/RowSpan", 1) != 1 for row in rows for c in row.children):
            raise ValueError("Сложные объединения строк требуют ручной проверки.")
        caption = None
        label = None
        explicit = next((c for c in block.children if isinstance(c, Node) and c.kind == "Caption"), None)
        if explicit and explicit.text:
            caption = self.doc.add_paragraph(explicit.text, "GOSTCaption")
            caption.paragraph_format.keep_with_next = True
            match = re.match(r"Таблица\s+([0-9А-ЯЁ.]+)", caption.text)
            if match:
                label = match[1].rstrip(".")
        elif len(data[0]) == 1 and data[0][0].startswith(("Таблица ", "Листинг ")):
            caption = self.doc.add_paragraph(data.pop(0)[0], "GOSTCaption")
            caption.paragraph_format.keep_with_next = True
            match = re.match(r"Таблица\s+([0-9А-ЯЁ.]+)", caption.text)
            if match:
                label = match[1]
            rows.pop(0)
        if not rows or len(set(map(len, data))) != 1:
            raise ValueError("Таблица с неодинаковым числом ячеек требует ручной проверки.")
        n = len(data[0])
        # Approximate the original column balance from the header and cell text.
        weights = [max(7, min(22, max(len(x) for x in col))) ** .6 for col in zip(*data)]
        widths = [165 * x / sum(weights) for x in weights]
        t = _grid(self.doc, widths, True)
        cuts = self.breaks.pop(label, set()) if label else set()
        headers = []
        count = 0
        if not cuts and len({r.page for r in rows}) > 1:
            self.warnings.append(f"Таблица {label or ''} занимает несколько листов. "
                                 "Проверьте продолжение и задайте границы через --table-break.")
        for row, values in zip(rows, data):
            if all(c.kind == "TH" for c in row.children):
                headers.append(values)
                _row(t, values, header=True)
                continue
            if count in cuts:
                cuts.remove(count)
                title = self.doc.add_paragraph("Продолжение таблицы " + label, "GOSTCaption")
                title.paragraph_format.page_break_before = True
                title.paragraph_format.keep_with_next = True
                t = _grid(self.doc, widths, True)
                for header in headers:
                    _row(t, header, header=True)
            _row(t, values)
            count += 1
        if cuts:
            raise ValueError(f"Нет строки после указанной границы таблицы {label}.")
        return caption or t.cell(0, 0).paragraphs[0]

    def _note(self, i):
        while i >= 0 and self.blocks[i].kind == "P":
            text = self.blocks[i].text
            if re.match(r"^Примечани[яе](?:\s|$)", text):
                return True
            if not re.match(r"^\d+ ", text):
                break
            i -= 1
        return False

    def render(self, i, block, section):
        kind = block.kind
        if re.fullmatch("H[1-4]", kind):
            structural = kind == "H1" and not re.match(r"^\d+\s", block.text)
            style = "GOSTSection" if structural else "Heading " + kind[1:]
            title = re.sub(r"^(ПРИЛОЖЕНИЕ [А-ЯЁ]) ", r"\1\n", block.text)
            p = self.doc.add_paragraph(title, style)
            if not self.doc.tables and len(self.doc.paragraphs) == 1:
                p.paragraph_format.page_break_before = False
            return p
        if kind == "Table":
            return self.table(block)
        if kind in {"P", "Span"}:
            if list(block.walk("Figure", "Table")):
                raise ValueError(f"С. {block.page+1}. Выделите вложенный рисунок или таблицу в отдельный блок.")
            style = "GOSTReference" if section.startswith("СПИСОК ИСПОЛЬЗОВАННЫХ") else "Normal"
            if self._note(i):
                style = "GOSTNote"
            p = self.doc.add_paragraph(style=style)
            self.inline(p, block)
            return p
        if kind == "Formula":
            p = self.doc.add_paragraph(style="GOSTEquation")
            self.math(p, block)
            return p
        if kind == "L":
            paragraphs = []
            for item in block.walk("LI"):
                p = self.doc.add_paragraph(style="GOSTList")
                label = next(item.walk("Lbl"), None)
                if label:
                    p.add_run(label.text + " ")
                self.inline(p, next(item.walk("LBody")))
                paragraphs.append(p)
            return paragraphs[0]
        if kind == "Div" and section == "СПИСОК ИСПОЛНИТЕЛЕЙ" and len(block.children) == 3:
            table = _grid(self.doc, [74, 35, 56], False)
            texts = [node.text for node in block.children]
            if not texts[1]:
                texts[1] = "____________"
            _row(table, texts)
            return table.cell(0, 0).paragraphs[0]
        if kind == "Div" and section in ("СОДЕРЖАНИЕ", "ОГЛАВЛЕНИЕ"):
            return self.outline(block)
        if kind == "Div" and section in ("ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ", "ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ",
                                          "ОПРЕДЕЛЕНИЯ, ОБОЗНАЧЕНИЯ И СОКРАЩЕНИЯ"):
            t = _grid(self.doc, [45, 120], False)
            group = iter(block.children)
            for name, description in zip(group, group, strict=True):
                _row(t, (name.text, description.text), terms=True)
            return t.cell(0, 0).paragraphs[0]
        caption = next(block.walk("Caption"), None)
        pic = next(block.walk("Figure"), None)
        code = next(block.walk("Code"), None)
        if pic or code:
            if pic:
                p = self.doc.add_paragraph(style="GOSTFigure")
                self.picture(p, pic)
            else:
                rows = [line.text for line in code.walk("P")] or [code.text]
                p = self.doc.add_paragraph("\n".join(rows), "GOSTCode")
            if caption:
                cap = self.doc.add_paragraph(caption.text, "GOSTCaption")
                cap.alignment = Align.CENTER
                p.paragraph_format.keep_with_next = True
            return p
        raise ValueError(f"С. {block.page+1}. Не поддержана структура {kind} в разделе {section}.")

    def save(self, output):
        section = ""
        for i, block in enumerate(self.blocks):
            if block.kind == "H1":
                section = block.text
            p = self.render(i, block, section)
            _bookmark(p, i)
            if block.kind == "Div" and next(block.walk("Figure"), None):
                # If a short conclusion follows a picture, keep them together.
                nxt = self.blocks[i+1] if i+1 < len(self.blocks) else None
                if nxt and nxt.kind == "P" and len(nxt.text) < 180:
                    self.doc.paragraphs[-1].paragraph_format.keep_with_next = True
        if self.breaks:
            raise ValueError("Не найдена таблица " + ", ".join(self.breaks))
        self.doc.save(output)


def generate(pdf: Path, destination: Path, equations, form_pages=0, breaks=None):
    """Only call with the PDF and resolved equations of the same compilation."""
    report = _Report(pdf, equations, form_pages, breaks)
    report.save(destination)
    result = check_docx(destination, title_page=bool(form_pages))
    result["warnings"].extend(report.warnings)
    result["stats"]["equations"] = sum(x is not None for x in report.equations.values())
    result["stats"]["formula_images"] = sum(x is None for x in report.equations.values())
    return result
