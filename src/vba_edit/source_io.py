"""Shared file writes for one-way exports and bidirectional sessions."""

import codecs
import io
import ntpath
import os
import re
import uuid
from pathlib import Path
from contextlib import contextmanager


@contextmanager
def open_vba_source(path: Path, encoding: str, errors: str = "strict"):
    """Recognise the UTF-8 signature before a Windows code page can reinterpret it."""
    with path.open("rb") as raw:
        if raw.peek(3).startswith(codecs.BOM_UTF8):
            encoding = "utf-8-sig"
        with io.TextIOWrapper(raw, encoding=encoding, errors=errors) as source:
            yield source


def is_reserved_path(path: str) -> bool:
    """Reject Windows device names, including in nested export directories."""
    if hasattr(ntpath, "isreserved"):
        return ntpath.isreserved(path)
    # Match the relevant Windows filename rules on Python 3.11 and 3.12 too.
    for part in re.split(r"[\\/]", path):
        if part in ("", ".", ".."):
            continue
        if part.endswith((" ", ".")) or re.search(r'[\x00-\x1f:*?"<>|]', part):
            return True
        stem = part.partition(".")[0].rstrip(" ").upper()
        if stem in {"CON", "PRN", "AUX", "NUL", "CONIN$", "CONOUT$"} or re.fullmatch(r"(COM|LPT)[1-9¹²³]", stem):
            return True
    return False


def atomic_bytes(path: Path, value: bytes) -> None:
    """Replace a file only after its new contents have been written successfully."""
    path.parent.mkdir(parents=True, exist_ok=True)
    # The suffix is deliberately not importable by Rubberduck rglob.
    temporary = path.with_name(f".{uuid.uuid4().hex}.bin")
    try:
        with temporary.open("xb") as stream:
            stream.write(value)
            stream.flush()
            os.fsync(stream.fileno())
        os.replace(temporary, path)
    finally:
        temporary.unlink(missing_ok=True)


def write_source_files(*files: tuple[Path, str, str]) -> None:
    """Encode all of a component's files before replacing any, using Windows line endings."""
    encoded = []
    for path, text, encoding in files:
        text = text.replace("\r\n", "\n").replace("\r", "\n").replace("\n", "\r\n")
        encoded.append((path, text.encode(encoding)))
    for path, data in encoded:
        atomic_bytes(path, data)
