import sys
import threading
from http.client import HTTPConnection
from json import dumps, loads

import pytest

from thunderbird_to_outlook import outlook
from thunderbird_to_outlook.app import OutlookApp, self_test
from thunderbird_to_outlook.report import Cancelled, Report


@pytest.fixture
def ui():
    app = OutlookApp().app
    threading.Thread(target=app.server.serve_forever, daemon=True).start()

    def call(name, body=None, **headers):
        conn = HTTPConnection("127.0.0.1", app.port, timeout=10)
        conn.request(
            "POST",
            f"/api/{name}",
            dumps(body or {}),
            {"X-App-Secret": app.secret, **headers},
        )
        resp = conn.getresponse()
        data = loads(resp.read())
        conn.close()
        return resp.status, data

    call.app = app
    yield call
    app.server.shutdown()
    app.server.server_close()


def test_scan_and_convert(ui, tmp_path):
    source = tmp_path / "mail"
    source.mkdir()
    (source / "Inbox").write_bytes(b"From -\nSubject: a\n\nx\n")
    (source / "Sent").write_bytes(b"From -\nSubject: b\n\nx\n")
    _, found = ui("scan", {"source": str(source)})
    assert [m["name"] for m in found["mailboxes"]] == ["Inbox", "Sent"]
    out = tmp_path / "out"
    assert ui("convert", {"folder": str(out), "mailboxes": [1]})[0] == 200
    ui.app.job.thread.join(timeout=10)
    _, job = ui("job")
    assert (job["state"], job["saved"]) == ("done", 1)
    assert [p.name for p in out.iterdir()] == ["Sent"]


def test_readable_errors(ui, tmp_path):
    status, answer = ui("scan", {"source": str(tmp_path)})
    assert status == 400
    assert "No Thunderbird mail" in answer["error"]
    assert ui("convert", {"folder": str(tmp_path), "mailboxes": []})[0] == 400


def test_other_websites_are_refused(ui):
    assert ui("start", **{"X-App-Secret": "wrong"})[0] == 403
    assert ui("start", **{"Host": "evil.example"})[0] == 403


def test_self_test():
    assert self_test() == 0


def fake_script(tmp_path, *lines, code=0):
    """Stands in for PowerShell: prints events like the real script does."""
    script = tmp_path / "fake.py"
    script.write_text(f"import sys\nfor l in {lines!r}: print(l)\nsys.exit({code})", "utf-8")
    return [sys.executable, str(script)]


def test_import_progress(tmp_path):
    command = fake_script(
        tmp_path,
        '{"event":"start","total":2,"skipped":3}',
        '{"event":"folder","name":"Inbox"}',
        '{"event":"saved","name":"a.eml"}',
        '{"event":"warning","name":"a.eml","reason":"date"}',
        "some other output",
        '{"event":"failed","name":"b.eml","reason":"broken"}',
        '{"event":"end","saved":1,"failed":1}',
    )
    report = Report()
    outlook.import_folder(tmp_path, report, tmp_path / "x.pst", command=command)
    assert (report.total, report.done, report.saved, report.skipped) == (2, 2, 1, 3)
    assert [p.reason for p in report.problems] == ["date", "broken"]


def test_import_errors(tmp_path):
    command = fake_script(tmp_path, '{"event":"error","reason":"No Outlook"}', code=1)
    with pytest.raises(outlook.OutlookError, match="No Outlook"):
        outlook.import_folder(tmp_path, Report(), command=command)
    command = fake_script(tmp_path, "it exploded", code=1)
    with pytest.raises(outlook.OutlookError, match="it exploded"):
        outlook.import_folder(tmp_path, Report(), command=command)


def test_import_cancel(tmp_path):
    command = fake_script(tmp_path, '{"event":"start","total":2}')
    with pytest.raises(Cancelled):
        outlook.import_folder(tmp_path, Report(is_cancelled=lambda: True), command=command)


@pytest.mark.skipif(sys.platform == "win32", reason="depends on Outlook being installed")
def test_import_is_blocked_without_outlook(ui, tmp_path):
    status, answer = ui("import", {"folder": str(tmp_path)})
    assert status == 400
    assert "Windows" in answer["error"]
