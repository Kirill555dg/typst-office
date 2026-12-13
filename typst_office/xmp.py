"""Small, conservative XMP reader/editor for PDF document properties."""
from __future__ import annotations

from lxml import etree as xml

from .language import language_tag

NS = {"x": "adobe:ns:meta/", "rdf": "http://www.w3.org/1999/02/22-rdf-syntax-ns#",
      "dc": "http://purl.org/dc/elements/1.1/", "pdf": "http://ns.adobe.com/pdf/1.3/"}
LANG = "{http://www.w3.org/XML/1998/namespace}lang"
# XMP dc:subject is a bag of subjects, not the Office document's subject.
FIELDS = {"Title": "dc:title", "Subject": "dc:description", "Author": "dc:creator",
          "Keywords": "pdf:Keywords", "Lang": "dc:language"}
_KINDS = {"Title": "Alt", "Subject": "Alt", "Author": "Seq", "Lang": "Bag"}


def _tag(key):
    ns, name = key.split(":")
    return "{" + NS[ns] + "}" + name


def _items(field, node):
    """Use keyed alternatives, ordered authors and an unordered language bag."""
    kind = _KINDS.get(field)
    if isinstance(node, str) or not len(node):
        value = node if isinstance(node, str) else node.text
        entries = [(None, value)] if value else []
    else:
        if (not kind or len(node) != 1 or node[0].tag != _tag("rdf:" + kind)
                or any(child.tag != _tag("rdf:li") or len(child) for child in node[0])):
            raise ValueError
        entries = [(child.get(LANG), child.text) for child in node[0] if child.text]
    if kind == "Alt":
        values = {tag or "x-default": text for tag, text in entries}
        if len({tag.lower() for tag in values}) != len(entries):
            raise ValueError
        return values
    if kind == "Seq":
        return tuple(text for _, text in entries)
    if kind == "Bag":
        values = tuple(text for _, text in entries)
        if not all(map(language_tag, values)):
            raise ValueError
        return values
    return entries[0][1] if entries else ""


class Packet:
    """Edit a rendered packet in place, keeping unrelated schemas and translations."""
    def __init__(self, pdf):
        if "/Metadata" in pdf.root_object:
            stream = pdf.root_object["/Metadata"]
            data = getattr(stream, "stream", stream).get_data()
            parser = xml.XMLParser(resolve_entities=False, no_network=True)
            root = xml.fromstring(data, parser)
            if root.getroottree().docinfo.doctype:
                raise ValueError
            self.rdf, = root.iter(_tag("rdf:RDF"))
        else:
            root = xml.Element(_tag("x:xmpmeta"), nsmap=NS)
            self.rdf = xml.SubElement(root, _tag("rdf:RDF"))
        self.descriptions = [d for d in self.rdf.findall(_tag("rdf:Description"))
                             if not d.get(_tag("rdf:about"))]
        self.data = {}
        self.nodes = {}
        for field, name in FIELDS.items():
            tag = _tag(name)
            for desc in self.descriptions:
                nodes = list(desc.findall(tag))
                if tag in desc.attrib:
                    nodes.append(desc.get(tag))
                if not nodes:
                    continue
                if field in self.nodes or len(nodes) > 1:
                    raise ValueError
                self.nodes[field] = (desc, nodes[0])
                self.data[field] = _items(field, nodes[0])

    def set(self, field, value):
        tag = _tag(FIELDS[field])
        if not self.descriptions:
            desc = xml.SubElement(self.rdf, _tag("rdf:Description"), {_tag("rdf:about"): ""})
            self.descriptions.append(desc)
        desc, node = self.nodes.get(field, (self.descriptions[0], None))
        if isinstance(node, str):
            del desc.attrib[tag]
            node = None
        if node is None:
            node = xml.SubElement(desc, tag, nsmap=NS)
        kind = _KINDS.get(field)
        if not kind:
            node.text = value
            return
        node.text = None
        group = node[0] if len(node) else xml.SubElement(node, _tag("rdf:" + kind))
        if kind == "Alt":
            items = {(li.get(LANG) or "x-default").lower(): li for li in group}
            for key, text in value.items():
                li = items.get(key.lower())
                if li is None:
                    li = xml.SubElement(group, _tag("rdf:li"), {LANG: key})
                li.text = text
                if key.lower() == "x-default":
                    group.insert(0, li)
        else:
            del group[:]
            for text in value:
                xml.SubElement(group, _tag("rdf:li")).text = text

    def serialize(self):
        return xml.tostring(self.rdf.getroottree(), encoding="utf-8")
