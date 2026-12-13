"""Audit the editable Word profile. Does not infer compliance from rendered pixels."""
from collections import Counter
from pathlib import Path
import posixpath
import re
from zipfile import ZipFile

from lxml import etree

from .word_layout import BODY_STEP, CAPTION_GAP, TABLE_GAP

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
RID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
SPECIAL = {
    "GOSTCaption", "GOSTCell", "GOSTLabel", "GOSTList", "GOSTCode", "GOSTFigure",
    "GOSTFootnote", "GOSTOutline", "GOSTForm", "GOSTEquation", "GOSTFooter",
    "GOSTReference", "GOSTNote", "GOSTContinuation", "GOSTTerm",
}


def _xml(archive, name):
    """Read only the required internal parts, never extract or follow external links."""
    if archive.getinfo(name).file_size > 64 * 1024**2:
        raise ValueError(f"Слишком большой XML в DOCX ({name}).")
    parser = etree.XMLParser(resolve_entities=False, no_network=True, load_dtd=False)
    root = etree.fromstring(archive.read(name), parser)
    if root.getroottree().docinfo.doctype:
        raise ValueError("DTD не поддерживается при проверке DOCX.")
    return root


def _on(val):
    return val in ("1", "true", "on")


def _val(element, prop, default=None):
    child = element.find(W + prop) if element is not None else None
    return child.get(W + "val", "1") if child is not None else default


def _attr(layers, prop, attr="val", default=None):
    # In OOXML a direct change to spacing.after does not reset inherited spacing.line.
    for layer in reversed(layers):
        child = layer.find(W + prop)
        if child is not None:
            value = child.get(W + attr, "1" if attr == "val" else None)
            if value is not None:
                return value
    return default


def _twips(value, mm):
    # Twentieths of a point. Word and Writer may differ by one unit on conversion.
    return value is not None and abs(int(value) - round(mm * 1440 / 25.4)) <= 1


class _Styles:
    def __init__(self, tree):
        self.by_id = {s.get(W + "styleId"): s for s in tree.findall(W + "style")}
        self.default = next((name for name, style in self.by_id.items()
                             if style.get(W + "type") == "paragraph"
                             and _on(style.get(W + "default"))), "Normal")
        self.defaults = tree.find(W + "docDefaults")

    def chain(self, key, kind):
        result = []
        seen = set()
        while key:
            if key in seen:
                raise ValueError("Циклическое наследование стилей DOCX.")
            seen.add(key)
            node = self.by_id.get(key)
            if node is None or node.get(W + "type") != kind:
                raise ValueError(f"Не найден стиль {key} ({kind}).")
            result.append(node)
            key = _val(node, "basedOn")
        return list(reversed(result))

    def layers(self, chain, name, direct):
        default = self.defaults.find(W + name + "Default") if self.defaults is not None else None
        nodes = [node.find(W + name) for node in [default, *chain] if node is not None]
        return [n for n in [*nodes, direct] if n is not None]

    def paragraph(self, p):
        props = p.find(W + "pPr")
        chain = self.chain(_val(props, "pStyle", self.default), "paragraph")
        return chain, self.layers(chain, "pPr", props)

    def run_errors(self, chain, run, bold, face="Times New Roman", size=14):
        direct = run.find(W + "rPr")
        character = self.chain(_val(direct, "rStyle"), "character")
        props = self.layers(chain + character, "rPr", None)
        # w:b toggles within the style hierarchy, but has absolute meaning on a run.
        weight = sum(_on(_val(prop, "b")) for prop in props) % 2 == 1
        if _val(direct, "b") is not None:
            weight = _on(_val(direct, "b"))
        if direct is not None:
            props.append(direct)
        faults = []
        if weight != bold:
            faults.append("нужно полужирное начертание" if bold else "нужно обычное начертание")
        for slot in ("ascii", "hAnsi"):
            font = next((n for p in reversed(props) if (n := p.find(W + "rFonts")) is not None
                         and (W + slot in n.attrib or W + slot + "Theme" in n.attrib)), None)
            if font is None or font.get(W + slot) != face or W + slot + "Theme" in font.attrib:
                faults.append("требуется " + face)
                break
        if _attr(props, "sz") != str(2 * size):
            faults.append(f"кегль должен быть {size} пт")
        color = next((n for p in reversed(props) if (n := p.find(W + "color")) is not None), None)
        if color is not None and (color.get(W + "val") != "000000" or W + "themeColor" in color.attrib):
            faults.append("цвет должен быть чёрным")
        if _on(_attr(props, "vanish")) or _on(_attr(props, "webHidden")):
            faults.append("скрытый текст")
        return faults


def _paragraph_errors(props, heading, structural, first, after_table=False):
    required = "center" if structural else ("left" if heading else "both")
    if _attr(props, "jc", default="left") != required:
        yield "неверное выравнивание (" + {"both": "нужно по ширине", "center": "нужно по центру",
                                                "left": "нужно по левому краю"}[required] + ")"
    if not _twips(_attr(props, "ind", "firstLine", "0"), 0 if structural else 12.5):
        yield "нужна строка без отступа" if structural else "отступ первой строки должен быть 12,5 мм"
    if any(_attr(props, "ind", k, "0") != "0"
           for k in ("left", "right", "start", "end", "hanging", "firstLineChars", "hangingChars")):
        yield "проверьте боковые отступы и выступ"
    if (_attr(props, "spacing", "lineRule", "auto") != "auto" or
            _attr(props, "spacing", "line", "240") not in (("240", "360") if heading else ("360",))):
        yield "проверьте межстрочный интервал"
    if not heading:
        expected = round(TABLE_GAP * 20) if after_table else 0
        if int(_attr(props, "spacing", "before", "0")) != expected or any(
                _attr(props, "spacing", k, "0") not in ("0", "false", "off")
                for k in ("after", "beforeLines", "afterLines", "beforeAutospacing", "afterAutospacing")):
            yield ("проверьте просвет после таблицы" if after_table
                   else "интервалы до и после абзаца должны быть нулевыми")
    if heading == 1 and not first and not _on(_attr(props, "pageBreakBefore")):
        yield "раздел должен начинаться с новой страницы"


def _page_field(p):
    for field in p.iter(W + "fldSimple"):
        if re.match(r"\s*PAGE\b", field.get(W + "instr", ""), re.I):
            return True
    instructions = []
    for node in p.iter(W + "fldChar", W + "instrText"):
        typ = node.get(W + "fldCharType")
        if typ == "begin":
            instructions.append("")
        elif instructions and typ == "end":
            if re.match(r"\s*PAGE\b", instructions.pop(), re.I):
                return True
        elif instructions and node.tag == W + "instrText":
            instructions[-1] += node.text or ""
    return False


def _form_section(body, sections, errors):
    """Recognize only a distinct, leading section consisting entirely of form paragraphs."""
    if len(sections) < 2:
        return 0, False
    last = sections[0].getparent().getparent()
    front = list(body)[:body.index(last)+1] if last.getparent() is body else []
    if not front or any(p.tag != W+"p" or _val(p.find(W+"pPr"), "pStyle") != "GOSTForm" for p in front):
        return 0, False
    count = 1 + sum(_on(_val(p.find(W+"pPr"), "pageBreakBefore")) for p in front[1:])
    wp = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
    fixed = any(p.find(".//"+wp+"anchor") is not None for p in front)
    if fixed:
        if len(front) != count:
            errors.append("Каждый цельный бланк должен занимать отдельную страницу.")
        for i, p in enumerate(front, 1):
            anchors = p.findall(".//"+wp+"anchor")
            if len(anchors) != 1 or len(p.findall(".//"+W+"drawing")) != 1:
                errors.append(f"Бланк {i}. Требуется ровно одно изображение.")
                continue
            anchor = anchors[0]
            box = anchor.find(wp+"extent")
            # Writer can round an edge by half a pixel of the 300 dpi source.
            tolerance = round(914400 / (2 * 300))
            if (box is None or any(abs(int(box.get(key, 0))/36000 - mm) > .1
                                   for key, mm in (("cx", 210), ("cy", 297))) or any(
                    not 0 <= int(anchor.findtext(
                        wp+"position"+axis+"[@relativeFrom='page']/"+wp+"posOffset") or "-1") <= tolerance
                    for axis in "HV")):
                errors.append(f"Бланк {i}. Изображение должно совпадать с границами A4.")
    return count, fixed


def _sections(archive, styles, sections, errors, title_page, forms, fixed):
    rels = {r.get("Id"): r for r in _xml(archive, "word/_rels/document.xml.rels")
            if r.get("TargetMode") != "External" and r.get("Type", "").endswith("/footer")}
    even = ("word/settings.xml" in archive.namelist()
            and _on(_val(_xml(archive, "word/settings.xml"), "evenAndOddHeaders")))
    footers = {}
    for i, section in enumerate(sections, 1):
        where = f"Раздел {i}. "
        size, margin = section.find(W + "pgSz"), section.find(W + "pgMar")
        if size is None or not _twips(size.get(W + "w"), 210) or not _twips(size.get(W + "h"), 297):
            errors.append(where + "Ожидается книжный лист A4.")
        for side, expected in (("left", 30), ("right", 15), ("top", 20), ("bottom", 20), ("gutter", 0)):
            if fixed and i == 1:
                expected = 0
            if margin is None or not _twips(margin.get(W + side, "0"), expected):
                field = {"left": "Левое поле", "right": "Правое поле", "top": "Верхнее поле",
                         "bottom": "Нижнее поле", "gutter": "Дополнительное поле переплёта"}[side]
                errors.append(where + f"{field} должно быть {expected} мм.")
        numbering = section.find(W + "pgNumType")
        if numbering is not None:
            start = numbering.get(W + "start")
            if numbering.get(W + "fmt", "decimal") != "decimal" or (
                    start is not None and (i != 1 or start != "1")):
                errors.append(where + "Нужна сквозная нумерация арабскими цифрами.")
        for ref in section.findall(W + "footerReference"):
            rel = rels.get(ref.get(RID))
            if rel is None:
                raise ValueError(where + "Отсутствует связь с нижним колонтитулом.")
            target = posixpath.normpath(posixpath.join("/word", rel.get("Target"))).lstrip("/")
            footers[ref.get(W + "type")] = list(_xml(archive, target).iter(W + "p"))
        separate = _on(_val(section, "titlePg"))
        required = ["default"] + (["even"] if even else [])
        if forms and i == 1:
            if footers or separate:
                errors.append("В разделе бланков требуется скрыть номера всех листов.")
            continue
        elif title_page and i == 1:
            if not separate or any(_page_field(p) or any(t.text for t in p.iter(W + "t"))
                                   for p in footers.get("first", [])):
                errors.append(where + "На титульном листе должен быть скрыт номер страницы.")
        elif separate:
            required.append("first")
        for kind in required:
            numbered = [p for p in footers.get(kind, []) if _page_field(p)]
            if len(numbered) != 1:
                errors.append(where + f"В нижнем колонтитуле {kind} требуется одно поле PAGE.")
                continue
            _, props = styles.paragraph(numbered[0])
            if _attr(props, "jc") != "center" or any(
                _attr(props, "ind", k, "0") != "0" for k in ("firstLine", "hanging", "left", "right")
            ):
                errors.append(where + "Номер страницы должен быть по центру без отступов.")


def check_docx(path: Path, *, title_page=True):
    """Validate the native, editable report profile, not all possible Word layouts."""
    errors, warnings = [], []
    special = Counter()
    with ZipFile(path) as archive:
        body = _xml(archive, "word/document.xml").find(W + "body")
        if body is None:
            raise ValueError("Отсутствует основной текст DOCX.")
        stock_properties = False
        if "docProps/core.xml" in archive.namelist():
            core = _xml(archive, "docProps/core.xml")
            if (core.findtext("{*}description") == "generated by python-docx" or
                    core.findtext("{*}created") == core.findtext("{*}modified") == "2013-12-23T23:15:00Z"):
                stock_properties = True
        styles = _Styles(_xml(archive, "word/styles.xml"))
        sections = list(body.iter(W + "sectPr"))
        if not sections:
            errors.append("Отсутствуют параметры листа.")
        forms, fixed = _form_section(body, sections, errors) if title_page else (0, False)
        _sections(archive, styles, sections, errors, title_page, forms, fixed)
    paragraphs = list(body.iter(W + "p"))
    stats = dict(sections=len(sections), paragraphs=len(paragraphs), body=0, headings=0,
                 first_numbered_page=forms + 1 if forms else (2 if title_page else 1),
                 special=0, tables=len(list(body.iter(W + "tbl"))),
                 pictures=len(list(body.iter(W + "drawing"))))
    if any(True for _ in body.iter(W + "txbxContent", W + "framePr", "{urn:schemas-microsoft-com:vml}textbox")):
        errors.append("В документе есть текстовые рамки вместо обычных абзацев.")
    for i, p in enumerate(paragraphs, 1):
        if any(True for _ in p.iterancestors(W + "txbxContent")):
            continue
        # Only direct w:t children. A text box run belongs to its own nested paragraph.
        runs = [r for r in p.iter(W + "r") if any(t.text for t in r.findall(W + "t"))
                and next(r.iterancestors(W + "p")) is p]
        if not runs and _val(p.find(W+"pPr"), "pStyle") != "GOSTEquation":
            continue
        chain, props = styles.paragraph(p)
        key = chain[-1].get(W + "styleId")
        prev = p.getprevious()
        after_table = prev is not None and prev.tag == W + "tbl"
        if key in SPECIAL:
            if key == "GOSTCaption":
                previous_style = _val(prev.find(W+"pPr"), "pStyle") if prev is not None else None
                caption = "".join(t.text or "" for t in p.iter(W+"t"))
                above = re.match(r"^(?:Таблица|Листинг|Продолжение (?:таблицы|листинга))\s", caption)
                table = (p.getnext() is not None and p.getnext().tag == W+"tbl"
                         and (above or previous_style not in {"GOSTCode", "GOSTFigure"}))
                if _attr(props, "jc", default="left") != ("left" if table else "center") or any(
                        int(_attr(props, "ind", side, "0")) for side in ("firstLine", "left", "right", "hanging")):
                    errors.append(f"Абзац {i}. Проверьте выравнивание подписи и отступы.")
                if not _on(_attr(props, "keepLines")) or not _on(_attr(props, "suppressAutoHyphens")):
                    errors.append(f"Абзац {i}. Удерживайте строки подписи вместе без переносов слов.")
                if table and not _on(_attr(props, "keepNext")):
                    errors.append(f"Абзац {i}. Подпись должна быть связана с таблицей.")
                if not table and int(_attr(props, "spacing", "after", "0")) != round(CAPTION_GAP * 20):
                    errors.append(f"Абзац {i}. Проверьте интервал после подписи рисунка.")
            if key == "GOSTEquation" and any(
                    int(_attr(props, "spacing", side, "0")) < round(BODY_STEP * 20)
                    for side in ("before", "after")):
                errors.append(f"Абзац {i}. Оставьте свободную строку сверху и снизу формулы.")
            special[key] += 1
            stats["special"] += 1
            if key not in {"GOSTForm", "GOSTFigure", "GOSTEquation"}:
                size = 12 if key in {"GOSTCell", "GOSTCode", "GOSTNote", "GOSTFootnote"} else 14
                face = "Courier New" if key == "GOSTCode" else "Times New Roman"
                issues = {issue for run in runs for issue in styles.run_errors(chain, run, False, face, size)}
                for issue in sorted(issues):
                    errors.append(f"Абзац {i} ({key}). {issue}.")
                lines = "240" if key in {"GOSTCaption", "GOSTCode", "GOSTFootnote"} else "360"
                if (_attr(props, "spacing", "lineRule", "auto") != "auto" or
                        _attr(props, "spacing", "line", "240") != lines):
                    errors.append(f"Абзац {i} ({key}). Проверьте межстрочный интервал.")
            continue
        name = f"Абзац {i} ({key}). "
        role = next((k for node in reversed(chain)
                     if (k := node.get(W + "styleId")) in ("Normal", "GOSTSection",
                         "Heading1", "Heading2", "Heading3", "Heading4")), None)
        if role is None or re.fullmatch("Heading[5-9]", key):
            errors.append(name + "Неизвестный стиль для основного текста.")
            continue
        structural = role == "GOSTSection"
        level = 1 if structural else (int(role[-1]) if role.startswith("Heading") else 0)
        stats["headings" if level else "body"] += 1
        errors.extend(name + e + "." for e in _paragraph_errors(props, level, structural, i == 1, after_table))
        seen = set()
        for n, run in enumerate(runs, 1):
            for issue in styles.run_errors(chain, run, level in (1, 2)):
                if issue not in seen:
                    errors.append(name + f"Фрагмент {n}, {issue}.")
                    seen.add(issue)
    if not stats["body"]:
        errors.append("Не найден основной текст из редактируемых абзацев.")
    if special:
        warnings.append("Отдельно проверьте специальные стили: " +
                        ", ".join(f"{key} ({n})" for key, n in sorted(special.items())) + ".")
    if stats["tables"] or stats["pictures"]:
        warnings.append("Проверьте геометрию таблиц и иллюстраций в PDF.")
    if stock_properties:
        warnings.append("Свойства похожи на шаблон python-docx. Сверьте с PDF через check-metadata.")
    return {"errors": errors, "warnings": warnings, "stats": stats}
