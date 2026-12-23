"""Filesystem helpers: safe names, and writes that never leave half a file behind."""

from __future__ import annotations

import os
import re
from collections.abc import Iterable
from pathlib import Path

_BAD_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f\x7f]')
_RESERVED = re.compile(r"^(con|prn|aux|nul|com[1-9]|lpt[1-9])(\..*)?$", re.IGNORECASE)


def safe_name(name: str | None, fallback: str = "untitled", max_len: int = 120) -> str:
    """Return ``name`` as a file or folder name that works on Windows, macOS and Linux."""
    name = _BAD_CHARS.sub("_", name or "").strip().rstrip(". ")
    if not name:
        return fallback
    if _RESERVED.match(name):
        name = "_" + name
    if len(name) > max_len:
        stem, ext = os.path.splitext(name)
        if len(ext) > 12:
            stem, ext = name, ""
        name = stem[: max_len - len(ext)].rstrip(". ") + ext
    return name


def write_stream(path: Path, chunks: Iterable[bytes], expected_size: int | None = None) -> int:
    """Write ``chunks`` to ``path``, which only appears once every byte has arrived."""
    path.parent.mkdir(parents=True, exist_ok=True)
    part = path.with_name(path.name + ".part")
    size = 0
    try:
        with open(part, "wb") as f:
            for chunk in chunks:
                f.write(chunk)
                size += len(chunk)
        if expected_size is not None and size != expected_size:
            raise OSError(f"incomplete download ({size} of {expected_size} bytes)")
        os.replace(part, path)
    finally:
        part.unlink(missing_ok=True)
    return size
