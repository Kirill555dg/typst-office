"""Local PDF review and delivery. Never changes the original or accepts a baseline automatically."""
import argparse
import json
import logging
from pathlib import Path
import sys
import tempfile


def _show_restore(info):
    result = info.get("metadata_restore", {})
    if result.get("status") == "restored":
        print("Проверенная копия PDF со свойствами эталона", result["file"])
    elif result.get("status") == "not_needed":
        print("Свойства PDF не требуют восстановления.")


def main(args=None):
    # Quartz can emit dozens of zero offsets in the cross-reference table.
    # Report the issue once without silencing other diagnostics or changing
    # logging for applications using the library.
    logger = logging.getLogger("pypdf._reader")
    def pdf_warning(record):
        if record.getMessage().startswith("Ignoring wrong pointing object ") and "(offset 0)" in record.getMessage():
            offsets.add(record.getMessage())
            return False
        return True
    offsets = set()
    logger.addFilter(pdf_warning)
    try:
        return _main(args)
    finally:
        logger.removeFilter(pdf_warning)
        if offsets:
            print("В PDF обнаружены нулевые смещения объектов. Проверьте исходную выгрузку редактора.",
                  file=sys.stderr)


def _main(args):
    cli = argparse.ArgumentParser(prog="typst-office", description="Собрать редактируемый документ из Typst и проверить его в Office.")
    from importlib.metadata import version
    cli.add_argument("--version", action="version", version="%(prog)s " + version("typst-office"))
    sub = cli.add_subparsers(dest="command", required=True)
    create = sub.add_parser("build", help="собрать .typ в редактируемый документ и проверить вёрстку")
    create.add_argument("source", type=Path)
    create.add_argument("format", choices=["docx", "odt", "pptx"])
    create.add_argument("output", type=Path, help="новый каталог для документа, PDF и результатов проверок")
    create.add_argument("--root", type=Path, help="корень проекта Typst")
    create.add_argument("--input", action="append", default=[], metavar="КЛЮЧ=ЗНАЧЕНИЕ")
    create.add_argument("--form-pages", type=int, default=0, help="число начальных страниц бланков")
    create.add_argument("--form-mode", choices=["auto", "fixed", "editable"], default="auto",
                        help="вставить бланки целиком (fixed) или восстановить строки (editable)")
    create.add_argument("--hide-form-numbers", action="store_true",
                        help="начать печатать сквозные номера после всех бланков (в fixed включено всегда)")
    create.add_argument("--table-break", action="append", default=[], metavar="НОМЕР:СТРОКА",
                        help="начать продолжение таблицы после указанной строки данных")
    create.add_argument("--engine", choices=["libreoffice", "microsoft", "both", "none"], default="libreoffice")
    create.add_argument("--no-auto-table-breaks", action="store_true",
                        help="проверить разрывы таблиц без автоматической перевёрстки")
    inspect = sub.add_parser("check-docx", help="проверить абзацы, шрифты и поля в документе Word")
    inspect.add_argument("document", type=Path)
    inspect.add_argument("--no-title", action="store_true", help="документ без титульного листа")
    properties = sub.add_parser("check-metadata", help="сверить свойства DOCX, ODT или PPTX с эталонным PDF")
    properties.add_argument("document", type=Path)
    properties.add_argument("--reference", type=Path, required=True, help="исходный PDF этой сборки")
    view = sub.add_parser("diff", help="сравнить два PDF")
    view.add_argument("before", type=Path)
    view.add_argument("after", type=Path)
    view.add_argument("output", type=Path, help="новая папка для HTML, PNG и JSON")
    view.add_argument("--threshold", type=int, default=0, help="допустимая разница канала RGB (0–255)")
    export = sub.add_parser("export", help="выгрузить DOCX, ODT или PPTX")
    export.add_argument("source", type=Path)
    export.add_argument("dest", type=Path)
    export.add_argument("--mode", choices=["editable", "faithful", "flow"], default="editable")
    check = sub.add_parser("roundtrip", help="проверить Office через обратный экспорт LibreOffice")
    check.add_argument("source", type=Path)
    check.add_argument("format", choices=["docx", "odt", "pptx"])
    check.add_argument("output", type=Path, help="новая папка для файлов и проверки")
    check.add_argument("--mode", choices=["editable", "faithful", "flow"], default="faithful")
    check.add_argument("--restore-paper", action="store_true",
                       help="отдельно вернуть исходные границы бумаги при совпадении всех пикселей")
    for cmd in (create, check):
        cmd.add_argument("--restore-metadata", action="store_true",
                         help="при потере свойств сохранить проверенную копию PDF редактора с языком и свойствами эталона")
    for cmd in (view, export, check, create):
        cmd.add_argument("--dpi", type=int, default=144)
    a = cli.parse_args(args)
    try:
        if a.command == "check-metadata":
            from pypdf import PdfReader
            from .metadata import from_pdf, verify
            audit = verify(a.document, from_pdf(PdfReader(a.reference)))
            print(json.dumps(audit, ensure_ascii=False, indent=2))
            return int(bool(audit["errors"] or audit.get("reference_issues")))
        if a.command == "check-docx":
            from .word_check import check_docx
            checks = check_docx(a.document, title_page=not a.no_title)
            print(json.dumps(checks, ensure_ascii=False, indent=2))
            return int(bool(checks["errors"]))
        if a.command == "build":
            from .build import build
            cuts = {}
            for cut in a.table_break:
                name, _, row = cut.rpartition(":")
                if not name or not row.isdecimal() or int(row) < 1:
                    raise ValueError("--table-break ожидает номер таблицы и строку, например А.1:22")
                cuts.setdefault(name, []).append(int(row))
            report = build(a.source, a.format, a.output, root=a.root, inputs=a.input, dpi=a.dpi,
                           form_pages=a.form_pages, form_mode=a.form_mode, hide_form_numbers=a.hide_form_numbers,
                           engine=a.engine, breaks=cuts,
                           auto_table_breaks=not a.no_auto_table_breaks, restore_metadata=a.restore_metadata)
            print((a.output / report["office"]).resolve())
            print((a.output / "checks.json").resolve())
            print(json.dumps(report["structure"]["stats"], ensure_ascii=False))
            for label, rows in report["pagination"]["automatic"].items():
                print(f"Таблица {label}. Продолжения после строк данных " + ", ".join(map(str, rows)))
            for info in report["renderings"].values():
                print(info["engine"], "·", info["review"])
                _show_restore(info)
                for warn in info.get("metadata_warnings", []):
                    print(info["engine"], "·", warn, file=sys.stderr)
                for warn in info.get("content", {}).get("warnings", []):
                    print(warn, file=sys.stderr)
            for msg in report["metadata"]["warnings"] + report["structure"]["warnings"] + report["errors"]:
                print(msg, file=sys.stderr)
            return int(bool(report["errors"]))
        if a.command == "diff":
            from .diff_pdf import compare
            changed = compare(a.before, a.after, a.output, a.dpi, a.threshold)
            info = json.loads((a.output / "report.json").read_text(encoding="utf-8"))
            print(json.dumps(info["summary"], ensure_ascii=False))
            print((a.output / "index.html").resolve())
            return int(changed)
        if a.command == "roundtrip":
            from .roundtrip import roundtrip
            data = roundtrip(a.source, a.format, a.output, a.mode, a.dpi, a.restore_paper,
                             restore_metadata=a.restore_metadata)
            for msg in data.get("metadata", {}).get("warnings", []):
                print(msg, file=sys.stderr)
            for key in ("raw", "restored"):
                if key in data:
                    print(key, json.dumps(data[key]["summary"]))
                    print((a.output / data[key]["review"]).resolve())
                    for warn in data[key].get("metadata_warnings", []):
                        print(warn, file=sys.stderr)
            restore = data.get("raw", {}).get("metadata_restore", {})
            _show_restore(data.get("raw", {}))
            if restore.get("status") == "failed":
                print(restore["error"], file=sys.stderr)
                return 1
            return int(not data["accepted"])
        from .office import convert
        if a.dest.exists() or a.dest.is_symlink():
            raise FileExistsError(f"Файл уже существует. Выберите новое имя для {a.dest}.")
        a.dest.parent.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryDirectory(dir=a.dest.parent) as tmp:
            out = Path(tmp) / a.dest.name
            audit = convert(a.source, out, a.mode, a.dpi)
            for msg in audit["warnings"]:
                print(msg, file=sys.stderr)
            # Same filesystem. Publish the entire file without a race to replace an existing document.
            a.dest.hardlink_to(out)
        print(a.dest.resolve())
        return 0
    except Exception as exc:
        print(f"typst-office: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
