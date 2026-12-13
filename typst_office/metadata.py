"""Publish source properties on newly generated Office files and verify the stored XML."""
from __future__ import annotations

from copy import copy
from dataclasses import dataclass, replace
from datetime import timezone
from importlib.metadata import version
from pathlib import Path
import re
from shutil import copyfileobj
from tempfile import TemporaryDirectory
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree as xml
from pypdf import PdfReader

from .pdf_metadata import render_warnings, source_properties
from .odt_metadata import NS as ODT_NS, audit_odt, update_odt

CORE = "docProps/core.xml"
APP = "docProps/app.xml"
NS = {
    "cp": "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
    "dc": "http://purl.org/dc/elements/1.1/",
    "dcterms": "http://purl.org/dc/terms/",
    "xsi": "http://www.w3.org/2001/XMLSchema-instance",
}
EP = "{http://schemas.openxmlformats.org/officeDocument/2006/extended-properties}"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"


@dataclass(frozen=True)
class Metadata:
    title: str
    author: str
    description: str
    keywords: str
    language: str
    created: str
    modified: str
    generator: str
    issues: tuple[str, ...] = ()


def from_pdf(pdf: PdfReader) -> Metadata:
    """Use only the public fields of the reference. Never copy arbitrary PDF dictionaries."""
    info = pdf.metadata
    properties, issues = source_properties(pdf)

    def text(key):
        value = properties.get(key, "")
        return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]", "", value)

    def date(attr):
        try:
            stamp = getattr(info, attr, None)
            if stamp is None:
                return ""
            # PDF dates without an offset are local times. Do not assign the host zone.
            if stamp.tzinfo is None:
                return stamp.isoformat(timespec="seconds")
            return stamp.astimezone(timezone.utc).isoformat(timespec="seconds").replace("+00:00", "Z")
        except (ValueError, TypeError, OverflowError):
            return ""

    return Metadata(text("Title"), text("Author"), text("Subject"), text("Keywords"),
                    text("Lang"), date("creation_date"),
                    date("modification_date"), "typst-office " + version("typst-office"), issues)


def drop_template_preview(office):
    """Both bundled templates ship a preview of an unrelated blank document."""
    package = office.part.package
    ids = [r.rId for r in package.iter_rels() if r.reltype.endswith("/metadata/thumbnail")]
    for rid in ids:
        if hasattr(package, "drop_rel"):  # python-pptx
            package.drop_rel(rid)
        else:
            package.rels.pop(rid)


def _properties(meta):
    # Word and LibreOffice export the Office subject to PDF /Subject.
    # Keep description as well for editors that expose it as a separate field.
    return {"dc:title": meta.title, "dc:creator": meta.author, "dc:description": meta.description,
            "dc:subject": meta.description, "cp:keywords": meta.keywords, "dc:language": meta.language,
            "dcterms:created": meta.created, "dcterms:modified": meta.modified}


def _tag(key):
    prefix, name = key.split(":")
    return "{" + NS[prefix] + "}" + name


def _read(data):
    try:
        root = xml.fromstring(data, xml.XMLParser(resolve_entities=False, no_network=True))
    except xml.XMLSyntaxError:
        raise ValueError("Повреждён XML свойств или стилей Office.") from None
    if root.getroottree().docinfo.doctype:
        raise ValueError("DTD не поддерживается при проверке свойств документа.")
    return root


def _dump(root):
    return xml.tostring(root, encoding="utf-8", xml_declaration=True, standalone=True)


def _language_nodes(root):
    # Only defaults and styles from the generator's blank templates. Preserve
    # per-run proofing languages from the actual document and slide content.
    if root.tag.startswith(W):
        for el in root.iter(W + "lang", W + "themeFontLang"):
            yield el, W + "val"
    else:
        for el in root.iter(A + "defRPr", A + "rPr", A + "endParaRPr"):
            if "lang" in el.attrib:
                yield el, "lang"


def _ooxml(parts, meta):
    # Rebuild just the property parts. The template's author, editor, revision,
    # editing duration and statistics do not describe the exported document.
    core = xml.Element(_tag("cp:coreProperties"), nsmap=NS)
    for name, value in _properties(meta).items():
        if value:
            child = xml.SubElement(core, _tag(name))
            child.text = value
            if name.startswith("dcterms:"):
                child.set(_tag("xsi:type"), "dcterms:W3CDTF")
    app = xml.Element(EP + "Properties", nsmap={None: EP[1:-1]})
    xml.SubElement(app, EP + "Application").text = meta.generator
    if "ppt/presentation.xml" in parts:
        deck = _read(parts["ppt/presentation.xml"])
        xml.SubElement(app, EP + "Slides").text = str(len(deck.findall(f"{P}sldIdLst/{P}sldId")))
    changes = {CORE: _dump(core), APP: _dump(app)}
    for path, data in parts.items():
        if path in (CORE, APP):
            continue
        tree = _read(data)
        for node, key in _language_nodes(tree):
            if key == W + "val":
                for attr in ("eastAsia", "bidi"):
                    node.attrib.pop(W + attr, None)
            if meta.language:
                node.set(key, meta.language)
            else:
                node.attrib.pop(key, None)
        changes[path] = _dump(tree)
    return changes


def _audit_ooxml(parts, meta, *, legacy_subject=False):
    core, app = _read(parts[CORE]), _read(parts[APP])
    errors = []
    for key, expected in _properties(meta).items():
        if key == "dc:subject" and legacy_subject:
            continue
        values = [el.text or "" for el in core.findall(_tag(key))]
        if values != ([expected] if expected else []):
            errors.append(f"Поле {key} расходится с эталонным PDF.")
    if any(core.find(_tag(key)) is not None for key in ("cp:lastModifiedBy", "cp:revision")) or (
            app.find(EP + "TotalTime") is not None):
        errors.append("В копию попала история редактирования шаблона.")
    if app.findtext(EP + "Application") != meta.generator:
        errors.append("Неверно указана программа экспорта.")
    for name, data in parts.items():
        if name in (APP, CORE):
            continue
        root = _read(data)
        if name == "word/styles.xml":
            default = root.find(f"{W}docDefaults/{W}rPrDefault/{W}rPr/{W}lang")
            if meta.language and (default is None or default.get(W + "val") != meta.language):
                errors.append("Не задан язык документа Word из эталонного PDF.")
        if name == "ppt/presentation.xml":
            style = root.find(f"{P}defaultTextStyle/{A}defPPr/{A}defRPr")
            if meta.language and (style is None or style.get("lang") != meta.language):
                errors.append("Не задан язык презентации из эталонного PDF.")
        if any(node.get(key, "") != meta.language for node, key in _language_nodes(root)):
            errors.append(f"Язык шаблона в {name} расходится с эталонным PDF.")
    return errors


def _parts(archive, kind):
    if kind == ".odt":
        names = {"meta.xml", "META-INF/manifest.xml", "styles.xml"}
    elif kind == ".docx":
        names = {CORE, APP, "word/styles.xml", "word/stylesWithEffects.xml", "word/settings.xml"}
    elif kind == ".pptx":
        names = {CORE, APP, "ppt/presentation.xml"}
        names.update(n for n in archive.namelist() if re.fullmatch(
            r"ppt/(slideMasters/slideMaster|slideLayouts/slideLayout)\d+\.xml", n))
    else:
        raise ValueError("Для сверки свойств нужен DOCX, PPTX или ODT.")
    found = [i for i in archive.infolist() if i.filename in names]
    if len(found) != len({i.filename for i in found}) or sum(i.file_size for i in found) > 32*1024**2:
        raise ValueError("Некорректный набор XML-файлов свойств.")
    return {i.filename: archive.read(i) for i in found}


def _previous_export(parts, kind, meta):
    """Recognize the old mapping only for existing packages with an intact description."""
    props = None
    if kind == ".odt":
        if "meta.xml" in parts:
            props = _read(parts["meta.xml"]).find("office:meta", ODT_NS)
        generator = props.findtext("meta:generator", namespaces=ODT_NS) if props is not None else ""
    else:
        generator = _read(parts[APP]).findtext(EP + "Application") if APP in parts else ""
        if generator == "typst-office 0.4.0" and CORE in parts:
            props = _read(parts[CORE])
    if re.fullmatch(r"typst-office [0-9]+(?:[.][0-9]+){2}", generator or ""):
        meta = replace(meta, generator=generator)
    legacy_subject = (generator == "typst-office 0.4.0" and bool(meta.description)
                      and props is not None and props.find(_tag("dc:subject")) is None
                      and [el.text for el in props.findall(_tag("dc:description"))] == [meta.description])
    return meta, legacy_subject


def verify(path: Path, meta: Metadata, *, generated=False):
    """Report differences, never include names, titles or other private values in JSON."""
    kind = path.suffix.lower()
    with ZipFile(path) as archive:
        parts = _parts(archive, kind)
    warnings = list(meta.issues)
    # When checking an earlier release, its actual converter version is valid.
    # A fresh export, however, must match the installed version exactly.
    meta, legacy_subject = (meta, False) if generated else _previous_export(parts, kind, meta)
    if legacy_subject:
        warnings.append("В typst-office 0.4.0 описание сохранено в dc:description. "
                        "Поле dc:subject отсутствует. Новая версия записывает оба поля.")
    if kind == ".odt":
        errors = audit_odt(parts, meta, legacy_subject=legacy_subject)
    else:
        base = "word/styles.xml" if kind == ".docx" else "ppt/presentation.xml"
        if not {CORE, APP, base} <= parts.keys():
            errors = ["В документе отсутствуют обязательные для экспорта XML-файлы свойств или стилей."]
        else:
            errors = _audit_ooxml(parts, meta, legacy_subject=legacy_subject)
    return {"errors": errors, "warnings": warnings, "reference_issues": bool(meta.issues),
            "source_fields": [k for k in vars(meta) if k not in ("generator", "issues") and getattr(meta, k)]}


def finalize(path: Path, meta: Metadata):
    """Apply to our own newly generated package, before publication or rendering."""
    kind = path.suffix.lower()
    with TemporaryDirectory(dir=path.parent) as tmp:
        staged = Path(tmp) / path.name
        with ZipFile(path) as src, ZipFile(staged, "w", compression=ZIP_DEFLATED) as out:
            parts = _parts(src, kind)
            changes = update_odt(parts, meta) if kind == ".odt" else _ooxml(parts, meta)
            for entry in src.infolist():
                data = changes.pop(entry.filename, None)
                if data is not None:
                    out.writestr(copy(entry), data)
                else:
                    # Do not keep full high-resolution page images in memory.
                    with src.open(entry) as before, out.open(copy(entry), "w") as after:
                        copyfileobj(before, after)
            for name, data in changes.items():
                out.writestr(name, data)
        audit = verify(staged, meta, generated=True)
        if audit["errors"]:
            raise ValueError(" ".join(audit["errors"]))
        staged.replace(path)
    return audit
