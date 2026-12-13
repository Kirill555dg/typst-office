"""Convert the native DOCX to an editable Writer document using a private profile."""
from pathlib import Path
import subprocess as sp
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from lxml import etree

from .odt import _MIME, _NS


def _check_text(path: Path) -> None:
    with ZipFile(path) as archive:
        if archive.read("mimetype") != _MIME.encode("ascii"):
            raise ValueError("LibreOffice вернул документ другого типа.")
        root = etree.fromstring(archive.read("content.xml"),
                                etree.XMLParser(resolve_entities=False, no_network=True))
    # A paragraph anchoring a page screenshot can still contain alternative
    # text, captions inside a drawing or an annotation. Ignore those nodes.
    found = root.xpath(
        "boolean(office:body/office:text//text:p//text()[normalize-space() "
        "and not(ancestor::draw:frame or ancestor::draw:text-box or ancestor::office:annotation)])",
        namespaces=_NS)
    if not found:
        raise ValueError("В ODT нет редактируемых абзацев основного текста.")


def to_odt(src: Path, dest: Path, binary: str) -> None:
    """Convert a generated DOCX, validating its ODT copy before exclusive publication."""
    src, dest = Path(src), Path(dest)
    if src.suffix.lower() != ".docx" or dest.suffix.lower() != ".odt":
        raise ValueError("Для Writer нужны DOCX на входе и ODT на выходе.")
    if dest.exists() or dest.is_symlink():
        raise FileExistsError(dest)
    dest.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=dest.parent) as tmp:
        folder = Path(tmp).resolve()
        output = folder / (src.stem + ".odt")
        run = sp.run([binary, "-env:UserInstallation=" + (folder / "profile").as_uri(),
                      "--headless", "--norestore", "--convert-to", "odt:writer8",
                      "--outdir", str(folder), str(src.absolute())],
                     capture_output=True, timeout=300)
        if run.returncode or output.is_symlink() or not output.is_file() or not output.stat().st_size:
            raise RuntimeError(f"LibreOffice не создал ODT (код {run.returncode}).")
        _check_text(output)
        dest.hardlink_to(output)
