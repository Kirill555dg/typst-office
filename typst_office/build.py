"""One Typst source, one reference PDF, an editable copy and independent rendering checks."""
from __future__ import annotations

import json
from pathlib import Path
import shutil
import subprocess as sp
from tempfile import TemporaryDirectory
import time

from pptx import Presentation
from pypdf import PdfReader
from .metadata import finalize, from_pdf
from .pdf_metadata import inspect_render
from .roundtrip import _digest, executable, _proof, _render
from .office import convert
from .word_native import generate
from .writer import to_odt


def _run(*args):
    return sp.run(args, stdout=sp.PIPE, check=True, timeout=300).stdout


def compile_typst(source, root, dest, inputs, query):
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
        fields = "selector(math.equation).or(raw.where(block: true))"
        return json.loads(_run("typst", "query", *args, str(source), fields)) if query else []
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


def _export(pdf, kind, eq, form_pages, breaks, dpi, forms):
    target = pdf.with_name("export." + kind)
    if kind == "pptx":
        background = []
        audit = convert(pdf, target, "editable", dpi, diagnostics=background)
        checks = _slides(target)
        checks["background"] = background
        if background:
            pages = ", ".join(str(item["page"]) for item in background)
            checks["warnings"].append("Проверьте текст в фоновых изображениях на слайдах " + pages + ".")
        return target, checks, audit
    docx = pdf.with_name("export.docx")
    checks = generate(pdf, docx, eq, form_pages, breaks, **forms)
    audit = checks.pop("metadata")
    if kind == "odt":
        to_odt(docx, target, executable())
        audit = finalize(target, from_pdf(PdfReader(pdf)))
        checks["warnings"].append("Профиль проверен в промежуточном DOCX. В ODT проверены свойства и наличие абзацев.")
    return target, checks, audit


def _paginate(reference, kind, eq, form_pages, breaks, engines, auto, dpi, forms):
    """Keep the original PDF fixed. Only publish the final Office file and its own renders."""
    from .table_pages import analyze_tables

    cuts = {label: sorted(set(rows)) for label, rows in (breaks or {}).items()}
    pagination = {"enabled": auto, "manual": {k: v[:] for k, v in cuts.items()},
                  "automatic": {}, "passes": 0}
    # A new caption and the repeated headings consume space. Re-measure after each
    # pass instead of assuming that subsequent pages have the same capacity.
    limit = 12
    while True:
        pagination["passes"] += 1
        dest = reference.parent / f'pass-{pagination["passes"]}'
        dest.mkdir()
        pdf = dest / "reference.pdf"
        pdf.hardlink_to(reference)
        target, checks, audit = _export(pdf, kind, eq, form_pages, cuts, dpi, forms)
        renders, proposals = {}, {}
        if not engines and checks["stats"].get("tables"):
            checks["warnings"].append("Без обратного экспорта нельзя проверить разрывы таблиц.")
        for name in engines:
            rendered, version = render(target, name)
            tables = None
            if kind != "pptx":
                tables = analyze_tables(dest / "export.docx", rendered)
                for label, rows in tables["breaks"].items():
                    candidates = set(rows) - set(cuts.get(label, []))
                    if candidates:
                        # Both editors must fit the first part. Do not cut twice
                        # when they differ by a single row on the same page.
                        first = min(candidates)
                        proposals[label] = min(proposals.get(label, first), first)
            renders[name] = rendered, version, tables
        if not auto or not proposals or pagination["passes"] >= limit:
            if auto and proposals:
                checks["errors"].append("Не удалось стабилизировать переносы таблиц. Уточните --table-break.")
            return pdf, target, checks, audit, renders, pagination
        for label, row in proposals.items():
            cuts.setdefault(label, []).append(row)
            cuts[label].sort()
            added = pagination["automatic"].setdefault(label, [])
            added.append(row)
            added.sort()
        # This is an unpublished intermediate run in our own TemporaryDirectory.
        shutil.rmtree(dest)


def build(src, kind, output, *, root=None, inputs=(), form_pages=0, engine="libreoffice",
          dpi=144, breaks=None, auto_table_breaks=True, restore_metadata=False,
          form_mode="auto", hide_form_numbers=False):
    if kind not in {"docx", "odt", "pptx"} or engine not in {"none", "libreoffice", "microsoft", "both"}:
        raise ValueError("Неизвестный формат или движок.")
    if restore_metadata and engine == "none":
        raise ValueError("--restore-metadata требует обратного экспорта. Выберите движок вместо --engine none.")
    if kind == "odt" and engine in {"both", "microsoft"}:
        raise ValueError("Для ODT используйте LibreOffice.")
    if kind == "pptx" and (form_pages or breaks):
        raise ValueError("Бланки и границы таблиц относятся к записке.")
    if form_mode not in ("auto", "fixed", "editable"):
        raise ValueError("Неизвестный режим вставки бланков.")
    if not form_pages and (form_mode != "auto" or hide_form_numbers):
        raise ValueError("Укажите число бланков через --form-pages.")
    forms = {"form_mode": form_mode, "hide_form_numbers": hide_form_numbers}
    if output.exists() or output.is_symlink():
        raise FileExistsError("Укажите новый каталог для результата.")
    if dpi <= 0:
        raise ValueError("DPI должен быть положительным.")
    output.parent.mkdir(exist_ok=True, parents=True)
    with TemporaryDirectory(dir=output.parent) as temp:
        reference = Path(temp).resolve() / "reference.pdf"
        eq = compile_typst(src, root, reference, inputs, kind != "pptx")
        engines = ("libreoffice", "microsoft") if engine == "both" else (() if engine == "none" else (engine,))
        pdf, target, checks, audit, renders, pagination = _paginate(
            reference, kind, eq, form_pages, breaks, engines, auto_table_breaks, dpi, forms)
        dest = pdf.parent
        docx = dest / "export.docx"
        result = {"source": src.name, "reference_sha256": _digest(pdf), "office": target.name,
                  "office_sha256": _digest(target), "typst": _run("typst", "--version").decode().strip(),
                  "structure": checks, "metadata": audit, "renderings": {}, "dpi": dpi, "errors": list(checks["errors"])}
        result["pagination"] = pagination
        for name, (rendered, version, tables) in renders.items():
            proof = _proof(pdf, rendered, dest / ("review-" + name), dpi)
            proof["engine"] = version
            proof.update(inspect_render(pdf, rendered, restore=restore_metadata))
            restoration = proof["metadata_restore"]
            if restoration["status"] == "failed":
                result["errors"].append(f"{name}: {restoration['error']}")
            result["renderings"][name] = proof
            if kind != "pptx":
                from .content_check import check_render
                from .outline_check import check_outline
                content = check_render(docx, rendered, form_pages=form_pages,
                                       first_number=checks["stats"]["first_numbered_page"], tables=tables)
                proof["tables"] = tables
                proof["outline"] = check_outline(docx, rendered)
                for section in (tables, proof["outline"]):
                    content["errors"].extend(section["errors"])
                    content.setdefault("warnings", []).extend(section["warnings"])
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
