"""Command line versions of both steps: ``mbox-to-eml`` and ``eml-to-outlook``."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from thunderbird_to_outlook import __version__, mbox, outlook
from thunderbird_to_outlook.localapp import fix_missing_console
from thunderbird_to_outlook.report import Report

SIGNS = {"info": " ", "ok": "+", "warn": "!", "error": "x"}


def _report() -> Report:
    return Report(on_message=lambda level, text: print(SIGNS[level], text, flush=True))


def convert_main(argv: list[str] | None = None) -> int:
    fix_missing_console()
    parser = argparse.ArgumentParser(
        prog="mbox-to-eml", description="Convert Thunderbird mailboxes to .eml files."
    )
    parser.add_argument("source", type=Path, help="Thunderbird mail folder")
    parser.add_argument("output", type=Path, help="folder for the .eml files")
    parser.add_argument(
        "--include-deleted",
        action="store_true",
        help="also convert mail that you deleted but Thunderbird has not removed yet",
    )
    parser.add_argument("--version", action="version", version=__version__)
    args = parser.parse_args(argv)
    mailboxes = mbox.find_mailboxes(args.source)
    if not mailboxes:
        print(f"Error: no Thunderbird mail found in {args.source}", file=sys.stderr)
        return 2
    report = _report()
    try:
        mbox.convert(mailboxes, args.output, report, args.include_deleted)
    except KeyboardInterrupt:
        print("\nStopped. Run the same command again to continue.")
        return 130
    print(
        f"\nDone. {report.saved} new, {report.skipped} already converted, "
        f"{report.duplicates} exact duplicates, {report.deleted} deleted mails left out."
    )
    return 1 if report.problems else 0


def import_main(argv: list[str] | None = None) -> int:
    fix_missing_console()
    parser = argparse.ArgumentParser(
        prog="eml-to-outlook", description="Import a folder of .eml files into classic Outlook."
    )
    parser.add_argument("source", type=Path, help="folder with .eml files")
    where = parser.add_mutually_exclusive_group()
    where.add_argument("--pst", type=Path, help=f"data file (default: {outlook.default_pst()})")
    where.add_argument("--store", help="name of a data file that is already open in Outlook")
    parser.add_argument("--limit", type=int, default=0, help="stop after this many mails")
    parser.add_argument("--version", action="version", version=__version__)
    args = parser.parse_args(argv)
    blocked = outlook.why_unavailable()
    if blocked:
        print(f"Error: {blocked}", file=sys.stderr)
        return 2
    report = _report()
    try:
        outlook.import_folder(args.source, report, args.pst, args.store, args.limit)
    except outlook.OutlookError as e:
        print(f"Error: {e}", file=sys.stderr)
        return 2
    except KeyboardInterrupt:
        print("\nStopped. Run the same command again to continue.")
        return 130
    print(
        f"\nDone. {report.saved} imported, {report.skipped} imported earlier, "
        f"{len(report.problems)} need attention."
    )
    return 1 if report.problems else 0
