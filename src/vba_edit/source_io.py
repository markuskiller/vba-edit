"""Shared file writes for one-way exports and bidirectional sessions."""

import ntpath
import os
import uuid
from pathlib import Path, PureWindowsPath


def is_reserved_path(path: str) -> bool:
    """Reject Windows device names, including in nested export directories."""
    if hasattr(ntpath, "isreserved"):
        return ntpath.isreserved(path)
    # Python 3.11 and 3.12 only check the last component for reserved names.
    return any(PureWindowsPath(part).is_reserved() for part in PureWindowsPath(path).parts)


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
