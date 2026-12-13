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

from .native_tags import Tagged, Node, Piece, text_runs
from .word_forms import append_fixed_forms, append_form, finish_forms, suggest_fixed
from .word_layout import CAPTION_GAP, TABLE_GAP, create, element, field
from .word_math import omml
from .word_code import match_code
from .word_check import check_docx
from .metadata import finalize, drop_template_preview


def _write(p, runs, target=None, *, compact_url=False, title=None, bookmark=None):
    """Keep language spans editable, including within a single hyperlink."""
    node = element("hyperlink") if target else None
    if isinstance(target, str) and target:
        rid = p.part.relate_to(target, RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
        node.set(qn("r:id"), rid)
    elif target:
        node.set(qn("w:anchor"), f"part{target[0]}")
    for i, (text, language) in enumerate(runs):
        if i == 0:
            text = text.lstrip()
        if i == len(runs)-1:
            text = text.rstrip()
        if compact_url:
            text = text.replace(" ", "")
        if title is not None:
            # The appendix title replaces one space with a single line break.
            text, title = title[:len(text)], title[len(text):]
        if not text:
            continue
        parts = text.split("\xad")
        run = p.add_run(parts[0])
        for tail in parts[1:]:
            run._r.append(element("softHyphen"))
            run.add_text(tail)
        if language:
            run._r.get_or_add_rPr().append(element("lang", val=language))
        if node is not None:
            node.append(run._r)
    if node is not None:
        p._p.append(node)
        if bookmark is not None:
            _bookmark(p, bookmark, node)


def _bookmark(p, i, link=None):
    start = element("bookmarkStart", id=i, name=f"part{i}")
    end = element("bookmarkEnd", id=i)
    if link is not None:
        link.addprevious(start)
        link.addnext(end)
    else:
        p._p.insert(1 if p._p.pPr is not None else 0, start)
        p._p.append(end)


def _check_cell_positions(grid, where):
    # A non-breakable Typst figure may overflow its sheet. PDFium then returns
    # truncated or empty values for cells drawn over one another. A successful
    # Office round trip of that already damaged text would be misleading.
    previous = {}
    for number, (values, _, _) in enumerate(grid, 1):
        for col, cell in enumerate(values):
            if not isinstance(cell, Node) or not cell.pieces:
                continue
            piece = cell.pieces[0]
            prev = previous.get(col)
            if prev is not None and prev.page == piece.page:
                bottom = max(prev.box[1], piece.box[1])
                top = min(prev.box[3], piece.box[3])
                height = min(prev.box[3]-prev.box[1], piece.box[3]-piece.box[1])
                if height > 0 and top-bottom > height/2:
                    raise ValueError(f"{where}, строка {number}. Ячейки наложились в PDF Typst. "
                                     "Разрешите перенос таблицы между страницами.")
            previous[col] = cell.pieces[-1]


def _widths(rows, data, art):
    """Retain the source column ratios when vertical rules bound the cells."""
    count = len(data[0])
    for row in rows:
        if len(row.children) != count or any(not cell.pieces for cell in row.children):
            continue
        page = row.page
        boxes = [cell.pieces[0].box for cell in row.children]
        # All cells of this row must belong to this particular grid.
        y = sum((b[1]+b[3]) / 2 for b in boxes) / count
        rules = sorted({(x0+x1)/2 for x0, y0, x1, y1 in art[page]
                        if x1-x0 <= 2 and y0 < y < y1})
        if len(rules) == count + 1 and all(
                left <= box[0] and box[2] <= right
                for box, left, right in zip(boxes, rules, rules[1:])):
            weights = [right-left for left, right in zip(rules, rules[1:])]
            break
    else:
        # Borderless or incomplete grid. Limit the effect of long individual values.
        weights = [max(7, min(22, max(map(len, col)))) ** .6 for col in zip(*data)]
    return [165 * x / sum(weights) for x in weights]


def _grid(doc, widths, border):
    t = doc.add_table(rows=0, cols=len(widths))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    if border:
        t.style = "Table Grid"
    margins = element("tblCellMar")
    for side in ("left", "right"):
        margins.append(element(side, w=40 if border else 34, type="dxa"))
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
    for j, (cell, value) in enumerate(zip(row.cells, values, strict=True)):
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP if terms else WD_CELL_VERTICAL_ALIGNMENT.CENTER
        p = cell.paragraphs[0]
        p.style = "GOSTTerm" if terms else "GOSTCell"
        if header:
            p.alignment = Align.CENTER
            p.paragraph_format.keep_with_next = True
        if terms and j == 1:
            p.paragraph_format.left_indent = Mm(6)
            p.paragraph_format.first_line_indent = Mm(-6)
            p.paragraph_format.tab_stops.add_tab_stop(Mm(6))
            value = re.sub(r"^—\s*", "—\t", value)
        if isinstance(value, Node):
            _write(p, list(text_runs(value.pieces)))
        else:
            p.add_run(value)
    return row


def _table_rows(rows, where):
    """Expand Typst's sparse TRs into Word grid slots, without duplicating text."""
    if not rows or not rows[0].children:
        raise ValueError(f"{where}. Пустая таблица.")
    remaining = [0] * len(rows[0].children)
    for i, row in enumerate(rows):
        cells = iter(row.children)
        header = bool(row.children) and all(c.kind == "TH" for c in row.children)
        values, merges = [], {}
        location = f"{where}, строка {i+1}"
        for j, left in enumerate(remaining):
            if left:
                if header:
                    raise ValueError(f"{location}. Объединение пересекает границу шапки.")
                values.append("")
                remaining[j] -= 1
                merges[j] = "continue"
                continue
            cell = next(cells, None)
            if cell is None:
                raise ValueError(f"{location}. Недостаточно ячеек.")
            if cell.attrs.get("/ColSpan", 1) != 1:
                raise ValueError(f"{location}. Не поддержано объединение столбцов.")
            span = cell.attrs.get("/RowSpan", 1)
            if not isinstance(span, int) or not 1 <= span <= len(rows)-i:
                raise ValueError(f"{location}. Некорректная высота объединения.")
            if span > 1:
                if header:
                    raise ValueError(f"{location}. Не поддержано объединение строк в шапке.")
                remaining[j] = span - 1
                merges[j] = "restart"
            values.append(cell)
        if next(cells, None) is not None:
            raise ValueError(f"{location}. Лишние ячейки или пересечение объединений.")
        yield values, header, merges


class _Report:
    def __init__(self, path, equations, form_pages, breaks, form_mode="auto", hide_form_numbers=False):
        self.table_number = 0
        self.breaks = {k: set(v) for k, v in (breaks or {}).items()}
        self.source = Tagged(path)
        if not 0 <= form_pages < len(self.source.sizes):
            raise ValueError("Укажите фактическое число начальных листов бланков.")
        self.doc = create(form_pages > 0, language=self.source.metadata.language)
        self.warnings = []
        self.equations = {}
        self.notes = None
        self.targets = defaultdict(list)
        self.citation_marks = {}
        self.blocks = []
        fixed = form_pages and (form_mode == "fixed" or
                                (form_mode == "auto" and suggest_fixed(path, form_pages)))
        self.form_mode = ("fixed" if fixed else "editable") if form_pages else "none"
        self.first_number = form_pages + 1 if fixed or hide_form_numbers else (2 if form_pages else 1)
        if fixed:
            append_fixed_forms(self.doc, path, form_pages)
            self.warnings.append("Бланки вставлены целыми страницами. Проверьте номера, уже напечатанные в оригинале.")
        elif form_pages:
            for i in range(form_pages):
                append_form(self.doc, path, i)
            if hide_form_numbers:
                finish_forms(self.doc, form_pages)
            self.warnings.append("Бланки восстановлены по печатным строкам. Для сдачи сверить с формой вуза.")
        formulae = []
        for block in self.source.paragraph_blocks():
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
            if block.kind == "LI" and next(block.walk("BibEntry"), None):
                label = next(block.walk("Lbl"), None)
                back = next(label.walk("Link"), None) if label else None
                if back and isinstance(back.target, tuple):
                    self.citation_marks[idx] = None
            formulae.extend(block.walk("Formula"))
        if not form_pages and self.blocks and self.blocks[0].kind != "H1":
            self.warnings.append("Титул не указан. Если в начале есть бланки, укажите --form-pages.")
        if not self.blocks:
            raise ValueError("В документе нет основного текста.")
        self.code = match_code(self.blocks, equations)
        equations = [e for e in equations if e.get("func") != "raw"]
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
        def emit(pieces, node=None):
            nonlocal last
            # Typst's optional break points belong in body text only. Keep URLs,
            # headings, captions and code free of discretionary word breaks.
            runs = list(text_runs(pieces, soft_hyphens=node is None and p.style.name == "Normal"))
            text = "".join(t for t, _ in runs)
            value = text.strip()
            if not value:
                if last and "\xa0" in text:
                    last = last.rstrip() + "\xa0"
                return
            if last and (last.endswith("\xa0") or text.startswith("\xa0")):
                p.add_run("\xa0")
            elif (last and (last[-1].isspace() or text[0].isspace()
                         or (last[-1].isalnum() and value[0].isalnum()))
                    and value[0] not in ".,:;)]?!»" and last[-1] not in "([«"):
                p.add_run(" ")
            if node and node.kind == "Formula":
                self.math(p, node)
            elif node and node.kind == "Link":
                url = isinstance(node.target, str) and value.replace(" ", "") == node.target
                target = self.target(node)
                mark = None
                # Several citations may share a paragraph. Bookmark the first
                # occurrence of each source that has a return link in its label.
                if (isinstance(target, tuple) and target[0] in self.citation_marks
                        and self.citation_marks[target[0]] is None):
                    mark = len(self.blocks) + target[0]
                    self.citation_marks[target[0]] = mark
                _write(p, runs, target, compact_url=url, bookmark=mark)
            else:
                _write(p, runs)
            last = text
        for child in block.inline_children():
            if isinstance(child, Piece):
                waiting.append(child)
            else:
                emit(waiting)
                waiting.clear()
                if child.kind == "Note":
                    self.footnote(p, child)
                elif child.kind != "Lbl":
                    emit(child.pieces, child)
        emit(waiting)

    def outline(self, block):
        label, number = block.children
        p = self.doc.add_paragraph(style="GOSTOutline")
        pf = p.paragraph_format
        pf.tab_stops.add_tab_stop(Mm(164.7), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
        pf.left_indent = Pt(max(0, label.pieces[0].box[0] - 86))
        pf.keep_together = True
        target = self.target(next(number.walk("Link")))
        _write(p, [(label.text.rstrip(". "), None)], target)
        p.add_run("\t")
        if target:
            field(p, f"PAGEREF part{target[0]} \\h", number.text)
        else:
            p.add_run(number.text)
        return p

    def table(self, block):
        self.table_number += 1
        rows = list(block.walk("TR"))
        caption = label = None
        explicit = next((c for c in block.children if isinstance(c, Node) and c.kind == "Caption"), None)
        first = rows[0].children if rows else []
        if explicit and explicit.text:
            caption = self.doc.add_paragraph(style="GOSTCaption")
            _write(caption, list(text_runs(explicit.pieces)))
        elif (len(first) == 1 and first[0].attrs.get("/RowSpan", 1) == 1
              and re.match(r"(?:Таблица|Листинг)\s+", first[0].text)):
            caption = self.doc.add_paragraph(style="GOSTCaption")
            _write(caption, list(text_runs(first[0].pieces)))
            rows.pop(0)
        if caption:
            caption.paragraph_format.keep_with_next = True
            match = re.match(r"Таблица\s+([0-9А-ЯЁ.]+)", caption.text)
            if match:
                label = match[1].rstrip(".")
        where = f"Таблица {label or self.table_number}, с. {block.page+1}"
        if any(node is not block for node in block.walk("Table")):
            raise ValueError(f"{where}. Вложенные таблицы не поддерживаются.")
        grid = list(_table_rows(rows, where))
        _check_cell_positions(grid, where)
        data = [[x.text if isinstance(x, Node) else x for x in values] for values, _, _ in grid]
        widths = _widths(rows, data, self.source.art)
        t = _grid(self.doc, widths, True)
        if len(rows) == 1 and len(rows[0].children) == 1:
            content = rows[0].children[0].children
            if len(content) == 1 and id(content[0]) in self.code:
                # A listing is a single breakable cell with native Word line breaks.
                p = t.add_row().cells[0].paragraphs[0]
                p.style = "GOSTCode"
                p.add_run(self.code[id(content[0])])
                return caption or p
        cuts = self.breaks.pop(label, set()) if label else set()
        headers = []
        count = 0
        for values, header, merges in grid:
            if header:
                headers.append(values)
                _row(t, values, header=True)
                continue
            if count in cuts:
                if "continue" in merges.values():
                    raise ValueError(f"{where}. Разрыв после строки данных {count} пересекает объединение.")
                cuts.remove(count)
                title = self.doc.add_paragraph("Продолжение таблицы " + label, "GOSTCaption")
                title.paragraph_format.page_break_before = True
                title.paragraph_format.keep_with_next = True
                t = _grid(self.doc, widths, True)
                for header in headers:
                    _row(t, header, header=True)
            row = _row(t, values)
            for col, mode in merges.items():
                row._tr.tc_lst[col].vMerge = mode
            count += 1
        if cuts:
            raise ValueError(f"{where}. Нет строки после указанной границы.")
        return caption or t.cell(0, 0).paragraphs[0]

    def _note(self, i):
        while i >= 0 and self.blocks[i].kind == "P":
            text = self.blocks[i].text
            if re.match(r"^Примечани[яе](?:\s|$)", text):
                return True
            if not re.match(r"^\d+\s", text):
                break
            i -= 1
        return False

    def render(self, i, block, section):
        kind = block.kind
        if re.fullmatch("H[1-4]", kind):
            structural = kind == "H1" and not re.match(r"^\d+\s", block.text)
            style = "GOSTSection" if structural else "Heading " + kind[1:]
            title = re.sub(r"^(ПРИЛОЖЕНИЕ\s[А-ЯЁ])\s", r"\1\n", block.text)
            p = self.doc.add_paragraph(style=style)
            _write(p, list(text_runs(block.pieces)), title=title)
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
        if kind == "LI":
            body = next(block.walk("LBody"))
            reference = next(body.walk("BibEntry"), None) is not None
            p = self.doc.add_paragraph(style="GOSTReference" if reference else "GOSTList")
            label = next(block.walk("Lbl"), None)
            if label and label.text:
                mark = self.citation_marks.get(i)
                if mark is not None:
                    _write(p, list(text_runs(label.pieces)), (mark,))
                else:
                    self.inline(p, label)
                p.add_run(" ")
            self.inline(p, body)
            return p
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
        code = next((node for node in block.walk("Code") if id(node) in self.code), None)
        if pic or code:
            if pic:
                p = self.doc.add_paragraph(style="GOSTFigure")
                self.picture(p, pic)
            else:
                p = self.doc.add_paragraph(self.code[id(code)], "GOSTCode")
            if caption:
                cap = self.doc.add_paragraph(style="GOSTCaption")
                _write(cap, list(text_runs(caption.pieces)))
                cap.alignment = Align.CENTER
                cap.paragraph_format.space_after = Pt(CAPTION_GAP)
                p.paragraph_format.keep_with_next = True
            return p
        raise ValueError(f"С. {block.page+1}. Не поддержана структура {kind} в разделе {section}.")

    def save(self, output):
        section = ""
        for i, block in enumerate(self.blocks):
            if block.kind == "H1":
                section = block.text.replace("\xa0", " ")
            p = self.render(i, block, section)
            _bookmark(p, i)
            before = p._p.getprevious()
            if (i == 0 and self.form_mode == "editable" and len(self.doc.sections) == 1
                    and block.kind != "H1"):
                p.paragraph_format.page_break_before = True
            if (before is not None and before.tag == qn("w:tbl") and
                    p.style.name in {"Normal", "GOSTNote", "GOSTList", "GOSTReference"}):
                p.paragraph_format.space_before = Pt(TABLE_GAP)
            if (block.kind == "P" and len(block.text) < 180 and i+1 < len(self.blocks)
                    and self.blocks[i+1].kind == "Div" and next(self.blocks[i+1].walk("Figure"), None)
                    and next(block.walk("Link"), None)):
                # Keep a short introduction with the picture it references.
                p.paragraph_format.keep_with_next = True
            if block.kind == "Div" and next(block.walk("Figure"), None):
                # If a short conclusion follows a picture, keep them together.
                nxt = self.blocks[i+1] if i+1 < len(self.blocks) else None
                if nxt and nxt.kind == "P" and len(nxt.text) < 180:
                    self.doc.paragraphs[-1].paragraph_format.keep_with_next = True
        if self.breaks:
            raise ValueError("Не найдена таблица " + ", ".join(self.breaks))
        drop_template_preview(self.doc)
        self.doc.save(output)


def generate(pdf: Path, destination: Path, equations, form_pages=0, breaks=None, *,
             form_mode="auto", hide_form_numbers=False):
    """Only call with the PDF and resolved equations of the same compilation."""
    report = _Report(pdf, equations, form_pages, breaks, form_mode, hide_form_numbers)
    report.save(destination)
    audit = finalize(destination, report.source.metadata)
    result = check_docx(destination, title_page=bool(form_pages))
    result["metadata"] = audit
    result["form_mode"] = report.form_mode
    if result["stats"]["first_numbered_page"] != report.first_number:
        result["errors"].append("Не совпадает первый лист с номером страницы.")
    result["warnings"].extend(report.warnings)
    result["stats"]["equations"] = sum(x is not None for x in report.equations.values())
    result["stats"]["formula_images"] = sum(x is None for x in report.equations.values())
    return result
