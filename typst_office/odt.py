"""Write fixed-layout ODF text documents with one internal PNG per page."""
from zipfile import ZIP_DEFLATED, ZIP_STORED, ZipFile

from lxml import etree as xml


_NS = {
    key: "urn:oasis:names:tc:opendocument:xmlns:" + value + ":1.0"
    for key, value in {
        "office": "office", "style": "style", "text": "text", "draw": "drawing",
        "svg": "svg-compatible", "fo": "xsl-fo-compatible", "manifest": "manifest",
    }.items()
}
_NS["xlink"] = "http://www.w3.org/1999/xlink"
_MIME = "application/vnd.oasis.opendocument.text"


def _add(parent, tag, **attrs):
    def name(s):
        prefix, local = s.split("_", 1)
        return "{%s}%s" % (_NS[prefix], local.replace("_", "-"))

    el = xml.Element(name(tag), nsmap=_NS if parent is None else None)
    if parent is not None:
        parent.append(el)
    for k, v in attrs.items():
        el.set(name(k), v)
    return el


class Odt:
    """Frames reside on individual paragraphs so Writer paginates at explicit breaks."""

    def __init__(self):
        self.pictures = []
        self.layouts = {}
        self.styles = _add(None, "office_document_styles", office_version="1.3")
        self.page_layouts = _add(self.styles, "office_automatic_styles")
        self.masters = _add(self.styles, "office_master_styles")
        self.content = _add(None, "office_document_content", office_version="1.3")
        self.auto = _add(self.content, "office_automatic_styles")
        self.text = _add(_add(self.content, "office_body"), "office_text")
        graphic = _add(self.auto, "style_style", style_family="graphic", style_name="Sheet")
        _add(graphic, "style_graphic_properties", style_wrap="run-through",
             style_horizontal_pos="from-left", style_horizontal_rel="page",
             style_vertical_pos="from-top", style_vertical_rel="page",
             fo_border="none", fo_padding="0pt", fo_margin="0pt")

    def add_page(self, png, w, h, guard):
        if (w, h) not in self.layouts:
            name = f"Paper{len(self.layouts) + 1}"
            self.layouts[w, h] = name
            lay = _add(self.page_layouts, "style_page_layout", style_name=name)
            _add(lay, "style_page_layout_properties", fo_page_width=f"{w}pt",
                 fo_page_height=f"{h}pt", fo_margin="0pt",
                 style_print_orientation="landscape" if w > h else "portrait")
            _add(self.masters, "style_master_page", style_name=name, style_page_layout_name=name)
        idx = len(self.pictures) + 1
        style = _add(self.auto, "style_style", style_name=f"Page{idx}", style_family="paragraph",
                     style_master_page_name=self.layouts[w, h])
        _add(style, "style_paragraph_properties", fo_break_before="page" if idx > 1 else "auto",
             fo_margin="0pt", fo_line_height="1pt")
        para = _add(self.text, "text_p", text_style_name=f"Page{idx}")
        frame = _add(para, "draw_frame", draw_style_name="Sheet", draw_name=f"Page{idx}",
                     text_anchor_type="paragraph", svg_x=f"{guard:.6f}pt", svg_y=f"{guard:.6f}pt",
                     svg_width=f"{w-2*guard:.6f}pt", svg_height=f"{h-2*guard:.6f}pt")
        path = f"Pictures/{idx}.png"
        self.pictures.append((path, png))
        _add(frame, "draw_image", xlink_href=path, xlink_type="simple", xlink_show="embed",
             xlink_actuate="onLoad")

    def save(self, dest):
        manifest = _add(None, "manifest_manifest", manifest_version="1.3")
        _add(manifest, "manifest_file_entry", manifest_media_type=_MIME, manifest_full_path="/",
             manifest_version="1.3")
        with ZipFile(dest, "w", compression=ZIP_DEFLATED) as z:
            # ODF requires mimetype to be the very first ZIP entry and uncompressed.
            z.writestr("mimetype", _MIME, compress_type=ZIP_STORED)
            for name, tree in (("content.xml", self.content), ("styles.xml", self.styles)):
                _add(manifest, "manifest_file_entry", manifest_media_type="text/xml", manifest_full_path=name)
                z.writestr(name, xml.tostring(tree, encoding="utf-8", xml_declaration=True))
            for name, png in self.pictures:
                _add(manifest, "manifest_file_entry", manifest_media_type="image/png", manifest_full_path=name)
                z.writestr(name, png.getvalue(), compress_type=ZIP_STORED)
            z.writestr("META-INF/manifest.xml", xml.tostring(manifest, encoding="utf-8", xml_declaration=True))
