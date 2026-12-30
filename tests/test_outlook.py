import sys
from types import SimpleNamespace as Obj

import pytest

from email_agent import cli, outlook, profile
from email_agent.mail import MailError, Outgoing


@pytest.fixture
def mail():
    return Outgoing.prepare(["reader@example.com"], "Meeting", "See you at ten.")


def test_setup_defaults_read_only_does_not_show_body(desktop, capsys):
    cli.run(cli.parser().parse_args(["setup", "--account", "owner@example.com"]))
    config = profile.load()
    assert config.account == "owner@example.com"
    assert not config.enable_send
    report = capsys.readouterr().out
    assert '"body_access": "text"' in report
    assert "private fixture" not in report
    assert "private fixture" not in profile.PATH.read_text()
    assert desktop.messages["B2"].UnRead
    assert not desktop.submitted
    cli.run(cli.parser().parse_args(["disconnect"]))
    with pytest.raises(MailError, match="setup"):
        profile.load()


def test_setup_by_number_and_optional_send(desktop, monkeypatch):
    monkeypatch.setattr("builtins.input", lambda _: "2")
    cli.run(cli.parser().parse_args(["setup", "--enable-send"]))
    assert profile.load().account == "owner@example.com"
    assert profile.load().enable_send
    assert not desktop.submitted


def test_list_without_selection_skips_nonmail_and_pages(desktop):
    page = desktop.box.list_messages(limit=1)
    assert [m["id"] for m in page["messages"]] == ["B2"]
    assert "body" not in page["messages"][0]
    assert page["next_offset"] == 2
    rest = desktop.box.list_messages(offset=page["next_offset"])
    assert [m["id"] for m in rest["messages"]] == ["B1"]
    assert rest["next_offset"] is None
    assert desktop.box.list_messages(folder="A3")["messages"][0]["id"] == "B3"


def test_read_chunks_and_preserves_unread(desktop):
    item = desktop.messages["B2"]
    item.Body = "가" * outlook.CHUNK + " end"
    page = desktop.box.read(item.EntryID)
    assert len(page["body"]) == outlook.CHUNK
    end = desktop.box.read(item.EntryID, page["next_offset"])
    assert end["body"] == " end" and end["next_offset"] is None
    assert item.UnRead


def test_protected_body_no_alternate_access(desktop):
    class Protected:
        Class = 43
        Parent = desktop.inbox

        @property
        def Body(self):
            raise PermissionError("sensitive")

        @property
        def HTMLBody(self):
            pytest.fail("Protection must be respected")

    desktop.messages["B2"] = Protected()
    assert desktop.box.probe("B2") == {"body_access": "unavailable"}
    with pytest.raises(MailError, match="protection"):
        desktop.box.read("B2")


def test_empty_inbox_and_blank_body(desktop):
    desktop.messages["B2"].Body = ""
    assert desktop.box.probe() == {"body_access": "empty", "characters": 0}
    desktop.inbox.Items.rows.clear()
    assert desktop.box.probe() == {"body_access": "no_mail_in_inbox"}


def test_cross_folder_search_escapes_quotes_and_reports_unavailable(desktop):
    result = desktop.box.search("O'Brien")
    assert [m["id"] for m in result["messages"]] == ["B3"]
    assert result["incomplete_folders"] == []
    assert "O''Brien" in desktop.work.Items.filters[0]
    desktop.work.Items.Restrict = lambda _: (_ for _ in ()).throw(PermissionError())
    assert desktop.box.search("test")["incomplete_folders"] == ["Inbox/Work"]
    with pytest.raises(MailError):
        desktop.box.search("%")


def test_stale_or_different_store_rejected(desktop):
    desktop.messages["B1"].Parent = Obj(StoreID="CAFE")
    with pytest.raises(MailError, match="unavailable"):
        desktop.box.read("B1")
    desktop.sender.DeliveryStore = desktop.other.DeliveryStore
    with pytest.raises(MailError, match="changed"):
        outlook.call(outlook.Mailbox.check)


@pytest.mark.parametrize(
    "to,subject,body",
    [
        ([], "Hi", "X"),
        (["a@example.com", "A@example.com"], "Hi", "X"),
        (["a@example.com; bad@example.com"], "Hi", "X"),
        (["a@example.com"], "Hi\r\nBcc: bad@example.com", "X"),
        (["a@example.com"], "Hi", "\033[2J"),
        (["a@example.com"], "Hi", "\u202etest"),
        (["a@example.com"], "Hi", ""),
    ],
)
def test_invalid_message(to, subject, body):
    with pytest.raises(MailError):
        Outgoing.prepare(to, subject, body)


def test_fail_closed_on_sender_mismatch(desktop, mail, monkeypatch):
    monkeypatch.setattr(
        outlook, "_bind_sender", lambda draft, _: setattr(draft, "SendUsingAccount", desktop.other)
    )
    with pytest.raises(MailError, match="sending account"):
        desktop.box.send(mail)
    assert not desktop.submitted


@pytest.mark.parametrize("resolved", [True, False])
def test_reject_redirected_or_unresolved_recipients(desktop, mail, resolved):
    def resolve():
        desktop.draft.Recipients.Item(1).AddressEntry.Address = "other@example.com"
        return resolved

    desktop.draft.Recipients.ResolveAll = resolve
    with pytest.raises(MailError, match="Nothing sent"):
        desktop.box.send(mail)
    assert not desktop.submitted


def test_send_unknown_outcome_never_retries(desktop, mail):
    def fail():
        desktop.submitted.append("attempt")
        raise RuntimeError("connection lost")

    desktop.draft.Send = fail
    with pytest.raises(MailError, match="Check Outbox"):
        desktop.box.send(mail)
    assert desktop.submitted == ["attempt"]


def test_read_only_even_when_called_directly(desktop, mail):
    box = outlook.Mailbox(desktop.app, desktop.config.model_copy(update={"enable_send": False}))
    for action in (box.send, box.open_compose):
        with pytest.raises(MailError, match="Read-only"):
            action(mail)
    assert not desktop.submitted


def test_register_uses_absolute_interpreter_and_stdio(monkeypatch):
    calls = []
    monkeypatch.setattr(cli.shutil, "which", lambda _: "codex")

    def run(cmd, check):
        calls.append(cmd)
        return Obj(returncode=0)

    monkeypatch.setattr(cli.subprocess, "run", run)
    cli.register()
    assert calls == [
        [
            "codex",
            "mcp",
            "add",
            "email-agent",
            "--",
            sys.executable,
            "-I",
            "-m",
            "email_agent",
            "serve",
        ]
    ]
