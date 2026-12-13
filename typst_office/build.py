"""One Typst source, one reference PDF, an editable copy and independent rendering checks."""
from __future__ import annotations

import json
from pathlib import Path
import subprocess as sp
from tempfile import TemporaryDirectory
import time

from pptx import Presentation
from pypdf import PdfReader
from .metadata import finalize, from_pdf, render_warnings
from .roundtrip import _digest, executable, _proof, _render
from .office import convert
from .word_native import generate
from .writer import to_odt


def _run(*args):
    return sp.run(args, stdout=sp.PIPE, check=True, timeout=300).stdout


def compile_typst(source, root, dest, inputs, math):
    source = source.resolve(strict=True)
    root = root.resolve(strict=True) if root else source.parent
    if not source.is_relative_to(root) or source.suffix.lower() != ".typ":
        raise ValueError("Нужен исходник .typ внутри --root.")
    args = ["--root", str(root), "--creation-timestamp", str(int(time.time()))]
    for pair in inputs:
        if "=" not in pair:
            raise ValueError("--input ожидает ключ=значение.")
        args.extend(["--input", pair])
    try:
        _run("typst", "compile", *args, str(source), str(dest))
        return json.loads(_run("typst", "query", *args, str(source), "math.equation")) if math else []
    except (sp.CalledProcessError, sp.TimeoutExpired):
        raise ValueError("Typst не смог обработать исходник. Проверьте проект и --root.") from None


def _slides(path):
    deck = Presentation(path)
    counts = [sum(bool(s.has_text_frame and s.text.strip()) for s in slide.shapes)
              for slide in deck.slides]
    errors = [] if any(counts) else ["В презентации нет редактируемых надписей."]
    warnings = ["Формулы и сложная графика могут остаться на фоне. Проверьте слайды вручную."]
    if not all(counts):
        warnings.append("На части слайдов нет текстовых блоков.")
    return {"stats": {"slides": len(counts), "text_shapes": sum(counts)},
            "errors": errors, "warnings": warnings}


def render(office, engine):
    if engine == "microsoft":
        from .macos_office import export_pdf
        dest = office.with_name("microsoft.pdf")
        return dest, export_pdf(office, dest)
    binary = executable()
    return _render(office, binary), _run(binary, "--version").decode().strip()


def build(src, kind, output, *, root=None, inputs=(), form_pages=0, engine="libreoffice",
          dpi=144, breaks=None):
    if kind not in {"docx", "odt", "pptx"} or engine not in {"none", "libreoffice", "microsoft", "both"}:
        raise ValueError("Неизвестный формат или движок.")
    if kind == "odt" and engine in {"both", "microsoft"}:
        raise ValueError("Для ODT используйте LibreOffice.")
    if kind == "pptx" and (form_pages or breaks):
        raise ValueError("Бланки и границы таблиц относятся к записке.")
    if output.exists() or output.is_symlink():
        raise FileExistsError(f"Выберите новый каталог вместо {output}.")
    if dpi <= 0:
        raise ValueError("DPI должен быть положительным.")
    output.parent.mkdir(exist_ok=True, parents=True)
    with TemporaryDirectory(dir=output.parent) as temp:
        dest = Path(temp).resolve() / "build"
        dest.mkdir()
        pdf = dest / "reference.pdf"
        eq = compile_typst(src, root, pdf, inputs, kind != "pptx")
        target = dest / ("export." + kind)
        if kind == "pptx":
            audit = convert(pdf, target, "editable", dpi)
            checks = _slides(target)
        else:
            docx = dest / "export.docx"
            checks = generate(pdf, docx, eq, form_pages, breaks)
            audit = checks.pop("metadata")
            if kind == "odt":
                to_odt(docx, target, executable())
                audit = finalize(target, from_pdf(PdfReader(pdf)))
                checks["warnings"].append("Профиль проверен в промежуточном DOCX. В ODT проверены свойства и наличие абзацев.")
        result = {"source": src.name, "reference_sha256": _digest(pdf), "office": target.name,
                  "office_sha256": _digest(target), "typst": _run("typst", "--version").decode().strip(),
                  "structure": checks, "metadata": audit, "renderings": {}, "dpi": dpi, "errors": list(checks["errors"])}
        engines = ("libreoffice", "microsoft") if engine == "both" else (() if engine == "none" else (engine,))
        if engines:
            original = from_pdf(PdfReader(pdf))
        for name in engines:
            rendered, version = render(target, name)
            proof = _proof(pdf, rendered, dest / ("review-" + name), dpi)
            proof["engine"] = version
            proof["metadata_warnings"] = render_warnings(original, rendered)
            result["renderings"][name] = proof
            if kind != "pptx":
                from .content_check import check_render
                content = check_render(docx, rendered, form_pages=form_pages)
            else:
                from .content_check import check_slides
                content = check_slides(target, rendered)
            if kind != "pptx" and proof.get("before_pages") != proof.get("after_pages"):
                content.setdefault("warnings", []).append(
                    f"В эталоне страниц: {proof['before_pages']}, после экспорта: {proof['after_pages']}. "
                    "Проверьте переносы, продолжения таблиц и оглавление.")
            proof["content"] = content
            result["errors"].extend(f"{name}: {error}" for error in content["errors"])
        (dest / "checks.json").write_text(json.dumps(result, indent=2, ensure_ascii=False) + "\n",
                                           encoding="utf-8")
        if output.exists() or output.is_symlink():
            raise FileExistsError(output)
        dest.rename(output)
    return result
