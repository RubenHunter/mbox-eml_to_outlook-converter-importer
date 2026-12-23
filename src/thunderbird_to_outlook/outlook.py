"""Runs the PowerShell import script and turns its output into progress."""

from __future__ import annotations

import json
import os
import subprocess
import sys
import tempfile
from importlib.resources import as_file, files
from pathlib import Path

from thunderbird_to_outlook.report import Cancelled, Report


class OutlookError(Exception):
    """An import problem described in plain words."""


def why_unavailable() -> str | None:
    """Why this computer cannot import into Outlook, or None when it can."""
    if sys.platform != "win32":
        return "Importing needs a Windows computer with classic Outlook."
    import winreg

    try:
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "Outlook.Application"))
    except OSError:
        return "Classic Outlook is not installed. The new Outlook app cannot be used for this."
    return None


def default_pst() -> Path:
    return Path.home() / "Documents" / "Outlook Files" / "Thunderbird Archive.pst"


def powershell() -> list[str]:
    root = os.environ.get("SYSTEMROOT", r"C:\Windows")
    exe = Path(root) / "System32" / "WindowsPowerShell" / "v1.0" / "powershell.exe"
    return [str(exe), "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File"]


def handle_event(event: dict, report: Report) -> None:
    kind, name = event.get("event"), event.get("name", "")
    if kind == "start":
        report.total = event["total"]
        report.skipped = event.get("skipped", 0)
    elif kind == "folder":
        report.current = name
    elif kind == "saved":
        report.saved += 1
        report.done += 1
        report.message(name, "ok")
    elif kind == "warning":
        report.problem("Imported with a gap", name, event["reason"])
    elif kind == "failed":
        report.done += 1
        report.problem("Not imported", name, event["reason"])
    elif kind == "error":
        raise OutlookError(event["reason"])


def import_folder(
    source: Path,
    report: Report,
    pst: Path | None = None,
    store: str | None = None,
    limit: int = 0,
    command: list[str] | None = None,
) -> None:
    script = files("thunderbird_to_outlook") / "import_eml.ps1"
    with as_file(script) as script_path, tempfile.TemporaryDirectory() as tmp:
        stop_file = Path(tmp) / "stop"
        args = [*(command or powershell()), str(script_path), "-Json"]
        args += ["-SourcePath", str(source), "-StopFile", str(stop_file), "-Limit", str(limit)]
        args += ["-StoreName", store] if store else ["-PstPath", str(pst or default_pst())]
        process = subprocess.Popen(
            args,
            stdin=subprocess.DEVNULL,
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            encoding="utf-8",
            errors="replace",
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        other: list[str] = []
        try:
            assert process.stdout  # noqa: S101
            for line in process.stdout:
                try:
                    event = json.loads(line)
                except ValueError:
                    other.append(line.strip())
                    continue
                if isinstance(event, dict):
                    handle_event(event, report)
                if report.is_cancelled():
                    stop_file.touch()  # the script stops after the mail it is working on
        except KeyboardInterrupt:
            stop_file.touch()
            process.wait(timeout=60)
            raise
        finally:
            if process.stdout:
                process.stdout.close()
        if process.wait() != 0:
            detail = " ".join(line for line in other if line)[-500:]
            raise OutlookError(f"The import stopped unexpectedly. {detail}".strip())
    if report.is_cancelled():
        raise Cancelled
