"""Round-trip a generated Office copy, recording the raw LibreOffice result even on failure."""
from __future__ import annotations

import hashlib
from importlib.metadata import version
import json
from pathlib import Path
import shutil
import subprocess as sp
from tempfile import TemporaryDirectory

from pypdf import PdfReader, PdfWriter
from pypdf.generic import RectangleObject

from .diff_pdf import compare
from .office import convert
from .pdf_metadata import inspect_render


def executable():
    for name in ("soffice", "libreoffice", "/Applications/LibreOffice.app/Contents/MacOS/soffice"):
        if program := shutil.which(name):
            return program
    raise FileNotFoundError("Установите LibreOffice или добавьте soffice в PATH.")


def _render(office: Path, binary: str):
    # Own profile and output directory prevent reusing a user's session or a stale file.
    engine = "impress" if office.suffix == ".pptx" else "writer"
    options = {
        "UseLosslessCompression": {"type": "boolean", "value": "true"},
        # Preserve text structure and span languages where the editor supports them.
        "UseTaggedPDF": {"type": "boolean", "value": "true"},
        "ReduceImageResolution": {"type": "boolean", "value": "false"},
    }
    with TemporaryDirectory() as profile:
        args = [binary, "-env:UserInstallation=" + Path(profile).resolve().as_uri(),
                "--headless", "--norestore", "--convert-to",
                "pdf:" + engine + "_pdf_Export:" + json.dumps(options, separators=(",", ":")),
                "--outdir", str(office.parent), str(office)]
        run = sp.run(args, capture_output=True, timeout=300)
    result = office.with_suffix(".pdf")
    if run.returncode or not result.is_file() or not result.stat().st_size:
        raise RuntimeError(f"LibreOffice не создал PDF (код {run.returncode}).")
    return result.rename(office.parent / "libreoffice.pdf")


def _digest(file):
    with file.open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest()


def _proof(source, result, folder, dpi):
    compare(source, result, folder, dpi=dpi, threshold=0)
    report = json.loads((folder / "report.json").read_text(encoding="utf-8"))
    return {
        "file": result.name, "sha256": _digest(result),
        "before_pages": report["before"]["pages"], "after_pages": report["after"]["pages"],
        "review": folder.name + "/index.html",
        "equal": not report["changed"],
        "same_raster": all(p["before_px"] == p["after_px"] and p["changed_pixels"] == 0
                           for p in report["pages"]),
        "summary": report["summary"],
    }


def _restore_paper(original, raw, target):
    """Only restore paper bounds on already pixel-identical sheets. Never copy page contents."""
    writer = PdfWriter(clone_from=str(raw))
    src = PdfReader(original)
    if len(src.pages) != len(writer.pages):
        return False
    for a, b in zip(src.pages, writer.pages):
        if any(p.rotation or p.user_unit != 1 or p.mediabox != p.cropbox
               or p.mediabox.lower_left != (0, 0) for p in (a, b)):
            return False
        for first, second in zip(a.mediabox, b.mediabox):
            if abs(float(first) - float(second)) > 0.1:
                return False
        # The PDF content streams, graphics and their transformation matrices are untouched.
        b.mediabox = RectangleObject(a.mediabox)
        b.cropbox = RectangleObject(a.mediabox)
    writer.write(str(target))
    return True


def roundtrip(source: Path, kind: str, output: Path, mode="faithful", dpi=144, restore_paper=False, *, restore_metadata=False):
    """The strict gate covers every pixel and the sheet geometry. No tolerance option."""
    if kind not in {"docx", "odt", "pptx"}:
        raise ValueError("Ожидается docx, odt или pptx.")
    if output.exists() or output.is_symlink():
        raise FileExistsError(f"Укажите новую папку. Уже существует {output}.")
    output.parent.mkdir(exist_ok=True, parents=True)
    binary = executable()
    with TemporaryDirectory(dir=output.parent) as temp:
        dest = Path(temp).resolve() / "run"
        dest.mkdir()
        pdf = dest / "input.pdf"
        shutil.copyfile(source, pdf)
        office = dest / ("export." + kind)
        audit = convert(pdf, office, mode, dpi)
        raw = _render(office, binary)
        direct = _proof(pdf, raw, dest / "review", dpi)
        direct.update(inspect_render(pdf, raw, restore=restore_metadata))
        data = {
            "schema_version": 1, "source": source.name, "source_sha256": _digest(pdf),
            "office": office.name, "office_sha256": _digest(office), "mode": mode,
            "dpi": dpi, "threshold": 0, "renderer": "pypdfium2 " + version("pypdfium2"),
            "libreoffice": sp.check_output([binary, "--version"], text=True, timeout=30).strip(),
            "metadata": audit, "raw": direct, "restore_paper_requested": restore_paper, "accepted": direct["equal"],
        }
        if restore_paper and direct["same_raster"] and not direct["equal"]:
            fixed = dest / "restored.pdf"
            if _restore_paper(pdf, raw, fixed):
                data["restored"] = _proof(pdf, fixed, dest / "review-restored", dpi)
                data["accepted"] = data["restored"]["equal"]
        pdf.unlink()
        (dest / "roundtrip.json").write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n",
                                              encoding="utf-8")
        if output.exists() or output.is_symlink():
            raise FileExistsError(output)
        dest.rename(output)
    return data
