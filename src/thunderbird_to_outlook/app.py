"""The web UI: start it with ``thunderbird-to-outlook``."""

from __future__ import annotations

import argparse
import urllib.request
from importlib.resources import files
from pathlib import Path

from thunderbird_to_outlook import __version__, mbox, outlook
from thunderbird_to_outlook.localapp import (
    Job,
    LocalApp,
    UserError,
    chosen_folder,
    fix_missing_console,
    open_folder,
)
from thunderbird_to_outlook.report import Report

TEST_SIZE = 25


class OutlookApp:
    def __init__(self) -> None:
        self.mailboxes: list[mbox.Mailbox] = []
        self.app = LocalApp(
            "thunderbird_to_outlook",
            {
                "start": self.start,
                "scan": self.scan,
                "convert": self.convert,
                "import": self.import_mail,
                "open": self.open,
            },
        )

    def start(self, body: dict) -> dict:
        return {
            "version": __version__,
            "found": [
                {"path": str(p), "name": p.name, "profile": p.parent.parent.name}
                for p in mbox.find_thunderbird()
            ],
            "folder": str(Path.home() / "Converted mail"),
            "pst": str(outlook.default_pst()),
            "import_blocked": outlook.why_unavailable(),
            "test_size": TEST_SIZE,
        }

    def scan(self, body: dict) -> dict:
        source = chosen_folder(body, "source")
        if not source.is_dir():
            raise UserError("That folder does not exist.")
        self.mailboxes = mbox.find_mailboxes(source)
        if not self.mailboxes:
            raise UserError(
                "No Thunderbird mail found there. Choose the folder that contains "
                "files such as Inbox and Sent."
            )
        return {"mailboxes": [{"name": m.name, "size": m.size} for m in self.mailboxes]}

    def convert(self, body: dict) -> dict:
        output = chosen_folder(body, "folder")
        wanted = set(body.get("mailboxes", []))
        chosen = [m for i, m in enumerate(self.mailboxes) if i in wanted]
        if not chosen:
            raise UserError("Choose at least one mail folder.")
        include_deleted = bool(body.get("include_deleted"))

        def work(job: Job) -> None:
            output.mkdir(parents=True, exist_ok=True)
            mbox.convert(chosen, output, self._report(job), include_deleted)

        return self.app.start_job("convert", work)

    def import_mail(self, body: dict) -> dict:
        blocked = outlook.why_unavailable()
        if blocked:
            raise UserError(blocked)
        source = chosen_folder(body, "folder")
        if not source.is_dir() or next(source.rglob("*.eml"), None) is None:
            raise UserError("There are no .eml files in that folder.")
        store = str(body.get("store") or "").strip() or None
        pst = None
        if not store:
            pst = chosen_folder(body, "pst")
            if pst.suffix.lower() != ".pst":
                raise UserError("The name of the Outlook data file must end in .pst")
        limit = TEST_SIZE if body.get("test") else 0

        def work(job: Job) -> None:
            report = self._report(job)
            report.current = "Starting Outlook"
            outlook.import_folder(source, report, pst, store, limit)

        return self.app.start_job("import", work)

    def open(self, body: dict) -> dict:
        open_folder(chosen_folder(body, "folder"))
        return {}

    @staticmethod
    def _report(job: Job) -> Report:
        report = Report(on_message=job.log, is_cancelled=job.is_cancelled)
        job.snapshot = report.snapshot
        return report


def self_test() -> int:
    """Used by CI to prove that a packaged app starts and contains its files."""
    import threading

    app = OutlookApp().app
    threading.Thread(target=app.server.serve_forever, daemon=True).start()
    base = f"http://127.0.0.1:{app.port}/"
    for name in ("", "app.css", "ui.js", "app.js"):
        with urllib.request.urlopen(base + name, timeout=10) as resp:
            if not resp.read():
                return 1
    app.server.shutdown()
    return 0 if (files("thunderbird_to_outlook") / "import_eml.ps1").is_file() else 1


def main(argv: list[str] | None = None) -> int:
    fix_missing_console()
    parser = argparse.ArgumentParser(
        prog="thunderbird-to-outlook", description="Move Thunderbird mail to Outlook."
    )
    parser.add_argument("--no-browser", action="store_true", help="only print the address")
    parser.add_argument("--self-test", action="store_true", help=argparse.SUPPRESS)
    parser.add_argument("--version", action="version", version=__version__)
    args = parser.parse_args(argv)
    if args.self_test:
        return self_test()
    OutlookApp().app.serve(open_browser=not args.no_browser)
    return 0
