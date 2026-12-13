"""Audit the editor's untouched PDF, optionally publish a verified metadata-only copy."""
from __future__ import annotations

from dataclasses import dataclass, field
import hashlib
import os
from pathlib import Path
from tempfile import TemporaryDirectory

from pypdf import PdfReader, PdfWriter
from pypdf.generic import DecodedStreamObject, NameObject, TextStringObject

from .language import language_tag
from .pdf_integrity import verify_integrity
from .xmp import FIELDS, Packet

_NAMES = {"Lang": "язык", "Author": "автора", "Title": "заголовок",
          "Subject": "описание", "Keywords": "ключевые слова"}


def _key(field, xmp):
    if xmp:
        return "xmp." + FIELDS[field]
    return "catalog.Lang" if field == "Lang" else "info." + field


def _digest(path):
    with path.open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest()


@dataclass
class _Snapshot:
    info: dict = field(default_factory=dict)
    packet: Packet | None = None
    values: dict = field(default_factory=dict)
    conflicts: set = field(default_factory=set)
    invalid: set = field(default_factory=set)

    def get(self, field, xmp):
        if xmp:
            return self.packet.data.get(field) if self.packet else None
        return self.info.get(field)


def _snapshot(pdf):
    result = _Snapshot()
    try:
        result.packet = Packet(pdf)
    except Exception:
        result.invalid.update(_key(f, True) for f in FIELDS)
    for name in FIELDS:
        try:
            container = pdf.root_object if name == "Lang" else pdf.metadata
            if container and "/" + name in container:
                text = container["/" + name]
                if not isinstance(text, str) or (name == "Lang" and text and not language_tag(text)):
                    raise ValueError
                result.info[name] = text
        except Exception:
            result.invalid.add(_key(name, False))
    # Resolve the document language before choosing localized alternatives.
    for name in ("Lang", *(n for n in FIELDS if n != "Lang")):
        simple, rich = result.info.get(name), result.get(name, True)
        if rich and name == "Lang":
            candidates = {item.lower() for item in rich}
            if (simple and simple.lower() not in candidates) or (not simple and len(candidates) != 1):
                result.conflicts.add(name)
                continue
            rich = simple or rich[0]
        elif rich and name in ("Title", "Subject"):
            localized = {key.lower(): text for key, text in rich.items()}
            default = localized.get("x-default") or localized.get(result.values.get("Lang", "").lower())
            if not default and not simple and len(set(rich.values())) != 1:
                result.conflicts.add(name)
                continue
            rich = default or (None if simple else next(iter(rich.values())))
        elif name == "Author" and rich:
            rich = ", ".join(rich)
        if simple and rich and simple != rich:
            result.conflicts.add(name)
        elif simple or rich:
            result.values[name] = simple or rich
    return result


def source_properties(pdf):
    """Only unambiguous descriptive values may be flattened into Office properties."""
    source = _snapshot(pdf)
    issues = []
    if source.conflicts:
        issues.append("Противоречивые поля эталона исключены из экспорта: " +
                      ", ".join(sorted(source.conflicts)) + ".")
    if source.invalid:
        issues.append("Не удалось прочитать поля эталона: " + ", ".join(sorted(source.invalid)) + ".")
    return source.values, tuple(issues)


def _structure(pdf):
    result = {"tagged": "/StructTreeRoot" in pdf.root_object, "inline_languages": None,
              "structure_languages": None}
    try:
        pending, seen, tags = [pdf.root_object.get("/StructTreeRoot")], set(), 0
        while pending:
            node = pending.pop()
            if node is None:
                continue
            node = node.get_object()
            if id(node) in seen:
                continue
            seen.add(id(node))
            if isinstance(node, dict):
                tags += int("/Lang" in node)
                pending.append(node.get("/K"))
            elif isinstance(node, list):
                pending.extend(node)
        result["structure_languages"] = tags
        spans = 0
        for page in pdf.pages:
            content = page.get_contents()
            if content is not None and b"/Lang" in content.get_data():
                spans += sum(op == b"BDC" and len(args) == 2 and isinstance(args[1], dict)
                             and "/Lang" in args[1] for args, op in content.operations)
        result["inline_languages"] = spans
    except Exception:
        pass  # Failure to inspect optional tags is not evidence that they are absent.
    return result


def _language(expected, actual):
    def parts(tag):
        subtags = tag.lower().split("-")
        i = 2 if len(subtags) > 1 and len(subtags[1]) == 4 else 1
        if i < len(subtags) and ((len(subtags[i]) == 2 and subtags[i].isalpha()) or
                                 (len(subtags[i]) == 3 and subtags[i].isdigit())):
            region = subtags.pop(i)
            return subtags, region
        return subtags, None

    left, old = parts(expected)
    right, new = parts(actual)
    if left[0] != right[0]:
        return "language_changed"
    if left != right:
        return "changed"  # Script or variant, not a region refinement.
    if old == new:
        return "match"
    return "region_added" if not old else "region_removed" if not new else "region_changed"


def _target(source, rendered, name):
    """Merge only confirmed properties. Keep other localized values from the editor."""
    value = source.values[name]
    wanted = source.get(name, True)
    current = rendered.get(name, True)
    if name in ("Title", "Subject"):
        variants = {**(current or {}), **(wanted or {}), "x-default": value}
        by_tag = {tag.lower(): (tag, text) for tag, text in variants.items()}
        return dict(by_tag.values())
    if name == "Author":
        if not wanted and current and ", ".join(current) == value:
            return current
        return wanted or (value,)
    if name == "Lang":
        # The catalogue gives the primary language. An XMP bag can also
        # describe intentional translations or runs in a second language.
        tags = {tag.lower(): tag for tag in (wanted or (value,))}
        primary = rendered.values.get("Lang", "").lower()
        for tag in current or ():
            if tag.lower() != primary:
                tags.setdefault(tag.lower(), tag)
        return tuple(tags.values())
    return value


def _status(source, rendered, name, xmp):
    key = _key(name, xmp)
    if key in source.invalid or key in rendered.invalid:
        return "unverifiable", "source_unreadable" if key in source.invalid else "editor_unreadable"
    if name in source.conflicts or name in rendered.conflicts:
        return "conflict", "source_conflict" if name in source.conflicts else "editor_conflict"
    expected, actual = source.get(name, xmp), rendered.get(name, xmp)
    if not actual:
        return ("lost", "missing_in_editor") if expected else ("absent", "both_empty")
    if name not in source.values:
        return "unexpected", "no_reference_value"
    target = _target(source, rendered, name) if xmp else source.values[name]
    if name == "Lang" and xmp:
        left, right = {v.lower() for v in target}, {v.lower() for v in actual}
        if left == right:
            return "match", "same_language_tags"
        if len(left) != 1 or len(right) != 1:
            return "changed", "different_language_tags"
        target, actual = target[0], actual[0]
    if name == "Lang":
        return _language(target, actual), "language_tag"
    if actual == target or (expected and actual == expected):
        return "match", "same_value"
    return "changed", "different_value"


def _compare(source, rendered):
    fields, warnings = {}, []
    for name in FIELDS:
        changes = []
        for xmp in (False, True):
            key = _key(name, xmp)
            status, reason = _status(source, rendered, name, xmp)
            fields[key] = {"status": status, "reason": reason}
            if status not in ("match", "absent", "region_added"):
                changes.append(key)
        if changes:
            warnings.append(f"Проверьте {_NAMES[name]} в PDF редактора ({', '.join(changes)}).")
    return fields, warnings


def render_warnings(meta, rendered):
    """Compatibility with the flattened Office property interface."""
    values = {"Title": meta.title, "Subject": meta.description, "Author": meta.author,
              "Lang": meta.language, "Keywords": meta.keywords}
    values = {key: value for key, value in values.items() if value}
    return _compare(_Snapshot(info=values, values=values), _snapshot(PdfReader(rendered)))[1]


def _signed(pdf):
    pending, seen = [pdf.root_object], set()
    while pending:
        obj = pending.pop().get_object()
        if not isinstance(obj, (dict, list)) or id(obj) in seen:
            continue
        seen.add(id(obj))
        if isinstance(obj, list):
            pending.extend(obj)
            continue
        if (obj.get("/Type") in ("/Sig", "/DocTimeStamp") or obj.get("/FT") == "/Sig"
                or "/ByteRange" in obj or "/DocMDP" in obj):
            return True
        pending.extend(obj.values())
    return False


def _write(raw, staged, source, rendered):
    writer = PdfWriter(str(raw), incremental=True)
    changed = []
    for name, value in source.values.items():
        if rendered.info.get(name) != value:
            if name == "Lang":
                writer.root_object[NameObject("/Lang")] = TextStringObject(value)
            else:
                if writer.metadata is None:  # pypdf 5 requires an explicit /Info dictionary.
                    writer.metadata = {}
                writer.add_metadata({"/" + name: value})
            changed.append(_key(name, False))
        target = _target(source, rendered, name)
        if rendered.get(name, True) != target:
            rendered.packet.set(name, target)
            changed.append(_key(name, True))
    if any(key.startswith("xmp.") for key in changed):
        stream = DecodedStreamObject()
        stream[NameObject("/Type")] = NameObject("/Metadata")
        stream[NameObject("/Subtype")] = NameObject("/XML")
        stream.set_data(rendered.packet.serialize())
        writer.root_object[NameObject("/Metadata")] = writer._add_object(stream)
    writer.write(str(staged))
    return changed


def _failed(message):
    return {"status": "failed", "error": message}


def _restore(raw, source, rendered, check):
    if source.invalid or rendered.invalid:
        return _failed("Не удалось прочитать все свойства PDF.")
    if source.conflicts or rendered.conflicts.difference(source.values):
        return _failed("Нельзя однозначно определить свойства по эталону.")
    if not any(item["status"] not in ("match", "absent", "unexpected")
               for item in check["fields"].values()):
        return {"status": "not_needed"}
    target = raw.with_suffix(".metadata.pdf")
    if target.exists() or target.is_symlink():
        return _failed("Копия PDF уже существует.")
    with TemporaryDirectory(dir=raw.parent) as tmp:
        staged = Path(tmp) / "copy.pdf"
        changed = _write(raw, staged, source, rendered)
        result = PdfReader(staged)
        fixed = _snapshot(result)
        fields, _ = _compare(source, fixed)
        residual = [k for k, item in fields.items() if item["status"] not in ("match", "absent")]
        if (any(fields[k]["status"] != "unexpected" for k in residual)
                or any(not fixed.get(k, False) or not fixed.get(k, True) for k in source.values)):
            return _failed("Повторная сверка свойств PDF не пройдена.")
        integrity = verify_integrity(raw, staged)
        if _digest(raw) != check["sha256"]:
            return _failed("Исходный PDF изменился во время проверки.")
        sha = _digest(staged)
        report = {"status": "restored", "file": target.name, "sha256": sha,
                  "changed_fields": changed, "residual_fields": residual, "integrity": integrity,
                  "metadata_check": {"fields": fields, "structure": _structure(result), "sha256": sha}}
        os.link(staged, target)  # Atomic no-clobber publication in the same filesystem.
        return report


def inspect_render(reference: Path, raw: Path, *, restore=False):
    """Keep the original observations even when restoration or verification fails."""
    result = {"metadata_restore": {"status": "not_requested"}}
    check = {}
    try:
        check["sha256"] = _digest(raw)
        src, dst = PdfReader(reference), PdfReader(raw)
        if src.is_encrypted or dst.is_encrypted:
            raise ValueError
        source, rendered = _snapshot(src), _snapshot(dst)
        check["fields"], result["metadata_warnings"] = _compare(source, rendered)
        check["structure"] = _structure(dst)
    except Exception:
        check["fields"] = {_key(f, x): {"status": "unverifiable", "reason": "unreadable_pdf"}
                           for f in FIELDS for x in (False, True)}
        check["structure"] = {}
        result["metadata_warnings"] = ["Не удалось прочитать свойства PDF."]
        if restore:
            result["metadata_restore"] = _failed("Повреждённый или зашифрованный PDF.")
    else:
        if restore:
            try:
                result["metadata_restore"] = (_failed("Подписанный PDF нельзя исправлять.")
                                              if _signed(src) or _signed(dst)
                                              else _restore(raw, source, rendered, check))
            except Exception:
                result["metadata_restore"] = _failed("Не удалось создать или проверить копию PDF.")
    result["metadata_check"] = check
    return result
