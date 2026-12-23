"""Finds Thunderbird mailboxes and splits them into .eml files.

A mailbox can be many gigabytes, so it is read line by line and only one message is in
memory at a time. Messages are copied byte for byte (apart from line endings), so
signatures, encodings and attachments survive.
"""

from __future__ import annotations

import hashlib
import os
import re
import sys
from collections.abc import Iterator
from dataclasses import dataclass
from email.utils import parsedate_to_datetime
from pathlib import Path
from typing import BinaryIO

from thunderbird_to_outlook.files import safe_name, write_stream
from thunderbird_to_outlook.report import Report

DELETED = 0x0008  # X-Mozilla-Status flag: deleted, but not yet removed from the file

_HEADER_LINE = re.compile(rb"^[!-9;-~]+[ \t]*:")
_ESCAPED_FROM = re.compile(rb"^>(>*From )", re.MULTILINE)
_STATUS = re.compile(rb"^X-Mozilla-Status:[ \t]*([0-9a-fA-F]{4})", re.MULTILINE)
_MOZILLA_HEADERS = re.compile(rb"^X-Mozilla-[^\n]*\n", re.MULTILINE)
_DATE = re.compile(rb"^Date:[ \t]*([^\n]*(?:\n[ \t][^\n]*)*)", re.MULTILINE | re.IGNORECASE)


@dataclass(frozen=True)
class Mailbox:
    path: Path
    folders: tuple[str, ...]  # for example ("Inbox", "Customers")
    size: int

    @property
    def name(self) -> str:
        return " / ".join(self.folders)


def is_mailbox(path: Path) -> bool:
    try:
        with open(path, "rb") as f:
            return f.read(5) == b"From "
    except OSError:
        return False


def find_mailboxes(root: Path) -> list[Mailbox]:
    """All mailboxes below ``root``. ``Inbox.sbd/`` holds the subfolders of ``Inbox``."""
    found = []
    for folder, _, names in os.walk(root):
        for name in names:
            path = Path(folder) / name
            if path.suffix.lower() in (".msf", ".eml") or not is_mailbox(path):
                continue
            parts = path.relative_to(root).parts
            folders = tuple(safe_name(re.sub(r"\.sbd$", "", part)) for part in parts)
            found.append(Mailbox(path, folders, path.stat().st_size))
    return sorted(found, key=lambda m: [f.lower() for f in m.folders])


def find_thunderbird() -> list[Path]:
    """Mail folders of the Thunderbird profiles on this computer."""
    home = Path.home()
    if sys.platform == "win32":
        bases = [Path(os.environ.get("APPDATA", home)) / "Thunderbird" / "Profiles"]
    elif sys.platform == "darwin":
        bases = [home / "Library" / "Thunderbird" / "Profiles"]
    else:
        bases = [
            home / ".thunderbird",
            home / ".var" / "app" / "org.mozilla.Thunderbird" / ".thunderbird",
            home / "snap" / "thunderbird" / "common" / ".thunderbird",
        ]
    folders = [
        folder
        for base in bases
        for kind in ("Mail", "ImapMail")
        for folder in base.glob(f"*/{kind}/*")
        if folder.is_dir()
    ]
    return sorted(f for f in folders if find_mailboxes(f))


def read_messages(f: BinaryIO) -> Iterator[bytes]:
    """Split an mbox file into messages.

    A line starting with ``From `` only starts a new message after an empty line and when a
    header follows. Other tools split on every such line and cut messages in half.
    """
    message: list[bytes] = []
    after_blank = True
    separator: bytes | None = None
    started = False
    for line in f:
        if separator is not None:
            if _HEADER_LINE.match(line):
                if started:
                    yield _clean(message)
                message = []
                started = True
            else:
                message.append(separator)
            separator = None
        elif after_blank and line.startswith(b"From "):
            separator = line
            continue
        message.append(line)
        after_blank = not line.strip(b"\r\n")
    if separator is not None:
        message.append(separator)
    if started and message:
        yield _clean(message)


def _clean(lines: list[bytes]) -> bytes:
    raw = b"".join(lines).replace(b"\r\n", b"\n")
    if raw.endswith(b"\n\n"):
        raw = raw[:-1]  # the empty line before the next separator
    return _ESCAPED_FROM.sub(rb"\1", raw)


def split_headers(message: bytes) -> tuple[bytes, bytes]:
    head, _, body = message.partition(b"\n\n")
    return head + b"\n", body


def is_deleted(headers: bytes) -> bool:
    match = _STATUS.search(headers)
    return bool(match and int(match.group(1), 16) & DELETED)


def file_name(headers: bytes, body: bytes) -> str:
    """A name that is the same on every run, so running twice never creates duplicates.

    Thunderbird changes its own headers when a mail is read, so they are left out.
    """
    digest = hashlib.sha256(_MOZILLA_HEADERS.sub(b"", headers) + b"\n" + body).hexdigest()[:16]
    day = "undated"
    match = _DATE.search(headers)
    if match:
        try:
            text = " ".join(match.group(1).decode("ascii", "replace").split())
            day = parsedate_to_datetime(text).strftime("%Y-%m-%d")
        except (ValueError, TypeError, IndexError, OverflowError):
            pass
    return f"{day}_{digest}.eml"


def convert(
    mailboxes: list[Mailbox], output: Path, report: Report, include_deleted: bool = False
) -> None:
    """Write every message to ``output/<folder>/<subfolder>/<date>_<id>.eml``."""
    report.total = sum(m.size for m in mailboxes)
    before = 0
    for mailbox in mailboxes:
        report.current = mailbox.name
        folder = output.joinpath(*mailbox.folders)
        seen: set[str] = set()
        saved = report.saved
        try:
            with open(mailbox.path, "rb") as f:
                for message in read_messages(f):
                    report.check_cancelled()
                    _save(message, folder, seen, report, include_deleted)
                    report.done = before + f.tell() if f.seekable() else report.done
        except OSError as e:
            report.problem(mailbox.name, "mailbox", str(e))
        before += mailbox.size
        report.done = before
        report.message(f"{mailbox.name}: {report.saved - saved} new messages", "ok")


def _save(
    message: bytes, folder: Path, seen: set[str], report: Report, include_deleted: bool
) -> None:
    headers, body = split_headers(message)
    if not include_deleted and is_deleted(headers):
        report.deleted += 1
        return
    name = file_name(headers, body)
    if name in seen:
        report.duplicates += 1
        return
    seen.add(name)
    if (folder / name).exists():
        report.skipped += 1
        return
    write_stream(folder / name, [message.replace(b"\n", b"\r\n")])
    report.saved += 1
