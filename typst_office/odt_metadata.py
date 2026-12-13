"""ODF 1.3, part 3 §§ 4.3.2 and 20.343. Work on generated packages only."""
import re

from lxml import etree

from .odt import _NS

NS = {**_NS, "dc": "http://purl.org/dc/elements/1.1/",
      "meta": "urn:oasis:names:tc:opendocument:xmlns:meta:1.0"}
MANIFEST = "META-INF/manifest.xml"


def _q(name):
    prefix, local = name.split(":")
    return f"{{{NS[prefix]}}}{local}"


def _read(data, expected):
    root = etree.fromstring(data, etree.XMLParser(resolve_entities=False, no_network=True))
    if root.getroottree().docinfo.doctype or root.tag != _q(expected):
        raise ValueError("Некорректная структура XML в ODT.")
    return root


def _bytes(root):
    return etree.tostring(root, encoding="utf-8", xml_declaration=True)


def _values(meta):
    # dc:creator is the *last editor* in ODF. A conversion provides no evidence
    # about the editor, number of editing sessions, or time spent editing.
    return {
        "dc:title": meta.title, "dc:description": meta.description, "dc:subject": meta.description,
        "meta:initial-creator": meta.author, "meta:keyword": meta.keywords,
        "dc:language": meta.language, "meta:generator": meta.generator,
        "meta:creation-date": meta.created, "dc:date": meta.modified,
        "dc:creator": "", "meta:editing-cycles": "", "meta:editing-duration": "",
    }


def _locale(language):
    # A full tag is allowed only if language, script and country cannot
    # represent it. For 'ru' do not silently reintroduce a template country.
    attrs = {key: None for key in ("fo:language", "fo:script", "fo:country",
                                    "style:rfc-language-tag")}
    if language:
        match = re.fullmatch(r"([a-zA-Z]{2,3})(?:-([a-zA-Z]{4}))?(?:-([a-zA-Z]{2}))?", language)
        if match:
            lang, script, region = match.groups()
            attrs.update({"fo:language": lang.lower(), "fo:script": script and script.title(),
                          "fo:country": region and region.upper()})
        else:
            attrs["style:rfc-language-tag"] = language
    return {_q(k): v for k, v in attrs.items()}


def _paragraphs(styles, create=False):
    """Update document defaults and Writer's Standard, preserving character styles."""
    common = styles.find("office:styles", NS)
    if common is None:
        if not create:
            return []
        common = etree.Element(_q("office:styles"))
        # Keep font declarations ahead of styles and automatic styles after.
        idx = next((i for i, x in enumerate(styles) if x.tag in
                    (_q("office:automatic-styles"), _q("office:master-styles"))), len(styles))
        styles.insert(idx, common)
    default = common.find("style:default-style[@style:family='paragraph']", NS)
    if default is None:
        if not create:
            return []
        default = etree.Element(_q("style:default-style"), {_q("style:family"): "paragraph"})
        common.insert(0, default)
    props = default.find("style:text-properties", NS)
    if props is None:
        if not create:
            return []
        props = etree.SubElement(default, _q("style:text-properties"))
    # Writer can explicitly restate the locale on this named style.
    standard = common.find("style:style[@style:name='Standard']/style:text-properties", NS)
    return [props] if standard is None else [props, standard]


def _entries(manifest):
    return manifest.findall("manifest:file-entry[@manifest:full-path='meta.xml']", NS)


def update_odt(parts: dict[str, bytes], meta) -> dict[str, bytes]:
    """Return only the XML replacements for Writer and fixed-layout ODT."""
    manifest = _read(parts[MANIFEST], "manifest:manifest")
    styles = _read(parts["styles.xml"], "office:document-styles")
    if "meta.xml" in parts:
        root = _read(parts["meta.xml"], "office:document-meta")
    else:
        root = etree.Element(_q("office:document-meta"), nsmap={k: NS[k] for k in ("office", "meta", "dc")})
        root.set(_q("office:version"), styles.get(_q("office:version"), "1.3"))
    fields = root.find("office:meta", NS)
    if fields is None:
        fields = etree.SubElement(root, _q("office:meta"))
    for name, value in _values(meta).items():
        for child in fields.findall(name, NS):
            fields.remove(child)
        if value:
            etree.SubElement(fields, _q(name)).text = value
    changes = {"meta.xml": _bytes(root)}
    entries = _entries(manifest)
    if len(entries) != 1 or entries[0].get(_q("manifest:media-type")) != "text/xml":
        for entry in entries:
            manifest.remove(entry)
        etree.SubElement(manifest, _q("manifest:file-entry"),
                         {_q("manifest:full-path"): "meta.xml", _q("manifest:media-type"): "text/xml"})
        changes[MANIFEST] = _bytes(manifest)
    locale = _locale(meta.language)
    for props in _paragraphs(styles, create=bool(meta.language)):
        for key, value in locale.items():
            if value is None:
                props.attrib.pop(key, None)
            else:
                props.set(key, value)
    changes["styles.xml"] = _bytes(styles)
    return {path: xml for path, xml in changes.items() if parts.get(path) != xml}


def audit_odt(parts: dict[str, bytes], meta, *, legacy_subject=False) -> list[str]:
    """Compare the final file to the source without printing private values."""
    errors = []
    try:
        entries = _entries(_read(parts[MANIFEST], "manifest:manifest"))
        if len(entries) != 1 or entries[0].get(_q("manifest:media-type")) != "text/xml":
            errors.append("В манифесте ODT нужна одна запись meta.xml типа text/xml.")
        root = _read(parts["meta.xml"], "office:document-meta")
        fields = root.findall("office:meta", NS)
        if len(fields) != 1:
            raise ValueError
        for name, value in _values(meta).items():
            if name == "dc:subject" and legacy_subject:
                continue
            values = [child.text for child in fields[0].findall(name, NS)]
            if values != ([value] if value else []):
                errors.append(f"В ODT неверно заполнено поле {name}.")
        props = _paragraphs(_read(parts["styles.xml"], "office:document-styles"))
        expected = _locale(meta.language)
        if (meta.language and not props) or any(
                p.get(k) != v for p in props for k, v in expected.items()):
            errors.append("Язык базового стиля ODT не совпадает с исходным документом.")
    except (KeyError, ValueError, etree.XMLSyntaxError):
        errors.append("Отсутствуют или повреждены данные о свойствах ODT.")
    return errors
