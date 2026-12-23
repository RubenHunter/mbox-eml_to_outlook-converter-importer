import io
import mailbox

import pytest

from thunderbird_to_outlook import cli
from thunderbird_to_outlook.mbox import (
    convert,
    file_name,
    find_mailboxes,
    find_thunderbird,
    read_messages,
    split_headers,
)
from thunderbird_to_outlook.report import Report


def mail(subject, body="hello\n", extra=""):
    date = "Date: Tue, 3 Mar 2020 10:00:00 +0100\n"
    return f"From - Tue Mar 03 10:00:00 2020\n{extra}Subject: {subject}\n{date}\n{body}\n".encode()


def run(source, out, **options):
    report = Report()
    convert(find_mailboxes(source), out, report, **options)
    return report


def subjects(out):
    found = {}
    for path in out.rglob("*.eml"):
        headers = path.read_bytes().split(b"\r\n\r\n")[0].decode()
        line = next(line for line in headers.splitlines() if line.startswith("Subject"))
        found.setdefault(path.parent.relative_to(out).as_posix(), []).append(line[9:])
    return {folder: sorted(names) for folder, names in found.items()}


@pytest.fixture
def profile(tmp_path):
    root = tmp_path / "Local Folders"
    (root / "Inbox.sbd" / "Work.sbd").mkdir(parents=True)
    (root / "Inbox").write_bytes(mail("one") + mail("two"))
    (root / "Inbox.msf").write_bytes(b"From index")
    (root / "msgFilterRules.dat").write_text('version="9"')
    (root / "Empty").touch()
    (root / "Inbox.sbd" / "Work").write_bytes(mail("three"))
    (root / "Inbox.sbd" / "Work.sbd" / "Done").write_bytes(mail("four"))
    return root


def test_folder_structure(profile, tmp_path):
    report = run(profile, tmp_path / "out")
    assert subjects(tmp_path / "out") == {
        "Inbox": ["one", "two"],
        "Inbox/Work": ["three"],
        "Inbox/Work/Done": ["four"],
    }
    assert (report.saved, report.done, report.problems) == (4, report.total, [])


def test_running_twice_adds_only_new_mail(profile, tmp_path):
    run(profile, tmp_path / "out")
    inbox = profile / "Inbox"
    inbox.write_bytes(mail("new") + inbox.read_bytes())
    report = run(profile, tmp_path / "out")
    assert (report.saved, report.skipped) == (1, 4)


def test_deleted_mail_is_left_out(profile, tmp_path):
    (profile / "Inbox").write_bytes(
        mail("kept", extra="X-Mozilla-Status: 0001\n")
        + mail("gone", extra="X-Mozilla-Status: 0009\n")
    )
    assert run(profile, tmp_path / "a").deleted == 1
    assert subjects(tmp_path / "a")["Inbox"] == ["kept"]
    run(profile, tmp_path / "b", include_deleted=True)
    assert subjects(tmp_path / "b")["Inbox"] == ["gone", "kept"]


def test_read_status_does_not_change_the_name():
    plain = file_name(*split_headers(b"Subject: a\n\nx\n"))
    assert plain == file_name(*split_headers(b"X-Mozilla-Status: 0001\nSubject: a\n\nx\n"))
    assert plain.startswith("undated_")
    assert file_name(b"Date: Tue, 3 Mar 2020 10:00:00 +0100\n", b"").startswith("2020-03-03_")


def test_from_lines_inside_a_mail_do_not_split_it():
    body = "Hi,\n\nFrom now on we meet at 10.\nSee you\n\n>From here it was escaped\n"
    messages = list(read_messages(io.BytesIO(mail("a", body) + mail("b"))))
    assert len(messages) == 2
    assert b"\nFrom now on we meet at 10.\nSee you\n\nFrom here it was escaped\n" in messages[0]


@pytest.mark.parametrize("ending", [b"\n", b"\r\n"])
def test_same_messages_as_the_python_library(tmp_path, ending):
    data = b"".join(mail(f"n{i}", "line\n\n\nend\n") for i in range(5)).replace(b"\n", ending)
    path = tmp_path / "box"
    path.write_bytes(data)
    expected = [m.get_payload().strip() for m in mailbox.mbox(path)]
    found = [split_headers(m)[1].decode().strip() for m in read_messages(io.BytesIO(data))]
    assert len(found) == 5
    assert found == [e.replace("\r\n", "\n") for e in expected]


def test_binary_and_unusual_mail_survives():
    raw = b"From -\nSubject: \xff\xfe\nDate: nonsense\n\n\x80\x81\n\n"
    (message,) = read_messages(io.BytesIO(raw))
    assert message == b"Subject: \xff\xfe\nDate: nonsense\n\n\x80\x81\n"
    assert list(read_messages(io.BytesIO(b""))) == []


def test_unsafe_folder_names(tmp_path):
    root = tmp_path / "mail"
    root.mkdir()
    (root / "CON").write_bytes(mail("a"))
    assert find_mailboxes(root)[0].folders == ("_CON",)


def test_finds_profiles(tmp_path, monkeypatch):
    monkeypatch.setattr("sys.platform", "linux")
    monkeypatch.setattr("pathlib.Path.home", lambda: tmp_path)
    account = tmp_path / ".thunderbird" / "x.default" / "Mail" / "Local Folders"
    account.mkdir(parents=True)
    assert find_thunderbird() == []
    (account / "Inbox").write_bytes(mail("a"))
    assert find_thunderbird() == [account]


def test_command_line(profile, tmp_path, capsys):
    assert cli.convert_main([str(profile), str(tmp_path / "out")]) == 0
    assert "4 new" in capsys.readouterr().out
    assert cli.convert_main([str(tmp_path / "nothing"), str(tmp_path / "out")]) == 2
