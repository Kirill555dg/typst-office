"""Optional local macOS renderer for generated DOCX and PPTX copies."""
from __future__ import annotations

from pathlib import Path
import re
import shutil
import subprocess as sp
import sys
import tempfile
from uuid import uuid4

_APPS = {
    ".docx": ("Microsoft Word", "com.microsoft.Word"),
    ".pptx": ("Microsoft PowerPoint", "com.microsoft.Powerpoint"),
}


def _script(ext: str) -> str:
    # Office uses HFS paths in Word and POSIX file references in PowerPoint.
    # No user input is interpolated into the script. Only the unique named copy
    # can be exported or closed, even if the foreground document changes.
    app = _APPS[ext][1]
    if ext == ".docx":
        kind = "document"
        opening = "open src read only true add to recent files false"
        saving = "save as docRef file name (dst as text) file format format PDF add to recent files false"
    else:
        kind = "presentation"
        opening = "open src"
        saving = "save docRef in dst as save as PDF"
    return f"""
on run argv
    set src to POSIX file (item 1 of argv) as alias
    set dst to POSIX file (item 2 of argv)
    set docName to item 3 of argv
    with timeout of 120 seconds
        tell application id "{app}"
            set appVersion to version
            {opening}
            -- Opening a large document may return before it is addressable by name.
            repeat 100 times
                if exists {kind} docName then exit repeat
                delay 0.1
            end repeat
            set docRef to {kind} docName
            set locationText to full name of docRef
            if locationText is not (item 1 of argv) and locationText is not (src as text) then error "Wrong temporary copy"
            try
                {saving}
            on error messageText number errNumber
                try
                    close {kind} docName saving no
                end try
                error messageText number errNumber
            end try
            if exists {kind} docName then close {kind} docName saving no
            return appVersion
        end tell
    end timeout
end run
"""


def export_pdf(office: Path, dest: Path) -> str:
    """Render a trusted generated file without opening or rewriting the original."""
    office, dest = Path(office), Path(dest)
    ext = office.suffix.lower()
    if ext not in _APPS or dest.suffix.lower() != ".pdf":
        raise ValueError("Для Microsoft Office нужны DOCX или PPTX на входе и PDF на выходе.")
    if sys.platform != "darwin":
        raise OSError("Локальная проверка Microsoft Office поддерживается только в macOS.")
    app, bundle = _APPS[ext]
    if dest.exists() or dest.is_symlink():
        raise FileExistsError(dest)
    # Deliver the output through the app's own scratch directory. A save
    # outside its sandbox may prompt for access to a folder or hang.
    scratch = Path.home() / "Library" / "Containers" / bundle / "Data" / "tmp"
    if not scratch.is_dir():
        raise FileNotFoundError(f"Установите и откройте {app} вручную перед первой проверкой.")
    with tempfile.TemporaryDirectory(prefix="typst-office.", dir=scratch) as name:
        source = Path(name) / f"proof-{uuid4().hex}{ext}"
        target = source.with_suffix(".pdf")
        shutil.copyfile(office, source)
        try:
            proc = sp.run(["/usr/bin/osascript", "-", str(source), str(target), source.name],
                          input=_script(ext), text=True, capture_output=True, timeout=300)
        except sp.TimeoutExpired as exc:
            raise TimeoutError(f"{app} не завершил экспорт. Проверьте открытые диалоги приложения.") from exc
        if proc.returncode:
            # Script errors can include the document path or Office content.
            code = re.search(r"\((-?\d+)\)\s*$", proc.stderr)
            number = code.group(1) if code else str(proc.returncode)
            raise RuntimeError(f"{app} не создал PDF (код {number}). Проверьте активацию, "
                               "открытые диалоги и разрешение macOS на автоматизацию.")
        if target.is_symlink() or not target.is_file():
            raise RuntimeError(f"{app} не создал файл PDF.")
        with target.open("rb") as stream:
            if stream.read(5) != b"%PDF-":
                raise RuntimeError(f"{app} не создал корректный PDF.")
            stream.seek(0)
            with dest.open("xb") as out:
                shutil.copyfileobj(stream, out)
    return f"{app} {proc.stdout.strip()}"
