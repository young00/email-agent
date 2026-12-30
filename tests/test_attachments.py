from io import BytesIO
from pathlib import Path
from types import SimpleNamespace as Obj
from zipfile import ZipFile

import pytest
from mcp.shared.memory import create_connected_server_and_client_session as session

from email_agent import attachments, cli, outlook
from email_agent.mail import MailError
from email_agent.server import create_server


def file(name, data, kind=1):
    def export(path):
        saved.append(Path(path))
        saved[-1].write_bytes(data)

    saved = []
    return Obj(FileName=name, Size=len(data), Type=kind, SaveAsFile=export, saved=saved)


def attach(desktop, *files):
    message = desktop.messages["B2"]
    message.Attachments = Obj(Count=len(files), Item=lambda i: files[i - 1])
    return message


@pytest.mark.anyio
async def test_read_only_mcp_attachment_flow(desktop):
    desktop.config.model_copy(update={"enable_send": False}).save()
    data = b"Order,Status\n1,Pending\n2,Pending\n3,Done\n"
    report = file(r"..\..\report.CSV", data)
    message = attach(desktop, file("image.gif", b"x"), report)
    async with session(create_server()) as client:
        args = {"message_id": "B2"}
        page = await client.call_tool("list_messages", {})
        assert page.structuredContent["messages"][0]["attachment_count"] == 2
        result = await client.call_tool("list_attachments", args)
        files = result.structuredContent["attachments"]
        assert not files[0]["supported"] and files[1]["index"] == 2
        assert files[1]["supported"] and not report.saved
        assert (await client.call_tool("read_attachment", {**args, "index": 0})).isError
        assert (await client.call_tool("read_attachment", {**args, "index": 3})).isError
        args["index"] = 2
        result = await client.call_tool("summarize_attachment", args)
        assert not result.isError, result.content
        summary = result.structuredContent
        assert "Pending (2)" in summary["summary"] and "text" not in summary
        result = await client.call_tool("read_attachment", args)
        assert "Row 4\t3\tDone" in result.structuredContent["text"]
        assert result.structuredContent["next_offset"] is None
    assert message.UnRead and not desktop.submitted
    assert len(report.saved) == 2
    assert all(p.name == "payload.csv" and not p.parent.exists() for p in report.saved)


@pytest.mark.anyio
async def test_markdown_is_opt_in_and_shows_protected_files(desktop, capsys):
    attach(
        desktop,
        file("orders.csv", b"ID,Status\n1,Approved"),
        file("pledge.pdf", b"<## NASCA DRM FILE ##>secret"),
    )
    async with session(create_server()) as client:
        args = {"message_id": "B2", "markdown": True}
        result = await client.call_tool("summarize_attachments", args)
        report = result.structuredContent["markdown"]
        assert "Approved (1)" in report and "NASCA DRM" in report and "secret" not in report
        assert result.structuredContent["attachments"][1]["status"] == "unavailable"
    cli.run(cli.parser().parse_args(["summarize-attachments", "B2", "--markdown"]))
    assert capsys.readouterr().out == report


def test_cli_text_and_offsets(desktop):
    def run(*args):
        return cli.run(cli.parser().parse_args(list(args)))

    text = "Welcome.\n" + "A" * attachments.PAGE + "\nPlease submit by Friday."
    attach(desktop, file("notes.md", text.encode()))
    assert run("attachments", "B2")["attachments"][0]["filename"] == "notes.md"
    first = run("read-attachment", "B2", "1")
    last = run("read-attachment", "B2", "1", "--offset", str(first["next_offset"]))
    assert first["text"] + last["text"] == text
    assert last["next_offset"] is None and not last["truncated"]
    assert "submit by Friday" in run("summarize-attachment", "B2", "1")["summary"]


def test_reject_unavailable_files_without_export(desktop):
    large = file("huge.txt", b"x")
    large.Size = attachments.MAX_BYTES + 1
    files = [file("a.txt", b"x", 5), file("a.pdf.exe", b"x"), large, file("a.txt", b"")]
    message = attach(desktop, *files)
    for i in range(1, len(files) + 1):
        with pytest.raises(MailError):
            desktop.box.attachment("B2", i)
    message.Parent = Obj(StoreID="CAFE")
    for action, args in [(desktop.box.list_attachments, ()), (desktop.box.attachment, (1,))]:
        with pytest.raises(MailError, match="unavailable"):
            action("B2", *args)
    assert not any(f.saved for f in files)


def test_partial_export_cleanup_and_redaction(desktop):
    report = file("file.txt", b"private")
    save = report.SaveAsFile

    def fail(path):
        save(path)
        raise PermissionError("private")

    report.SaveAsFile = fail
    attach(desktop, report)
    with pytest.raises(MailError, match="permissions") as err:
        desktop.box.attachment("B2", 1)
    assert "private" not in str(err.value) and not report.saved[0].parent.exists()


def test_reject_protected_and_oversized_payloads(desktop, monkeypatch):
    report = file("Orders.xlsx", b"<## NASCA DRM FILE - VER1.00 ##>secret")
    attach(desktop, report)
    with pytest.raises(MailError, match="NASCA DRM") as err:
        outlook.attachment_content("B2", 1)
    assert "secret" not in str(err.value)
    monkeypatch.setattr(attachments, "MAX_BYTES", 5)
    report.Size = 1
    with pytest.raises(MailError, match="limit"):
        desktop.box.attachment("B2", 1)
    assert all(not p.parent.exists() for p in report.saved)


def test_office_preflight():
    buffer = BytesIO()
    with ZipFile(buffer, "w") as archive:
        archive.writestr("../file.xml", b"x")
    with pytest.raises(MailError, match="paths"):
        attachments._extract(buffer.getvalue(), ".docx")


def test_summary_preserves_context_and_prioritizes_deadlines():
    text = "## Background\n" + "\n".join(f"Line {i}" for i in range(12))
    text += "\n## Proposed actions\nPlease sign by 3 May.\nPlease sign by 3 May."
    summary = attachments._highlights(text)
    assert summary.count("Please sign by 3 May.") == 1
    assert "Proposed actions" in summary and len(summary.splitlines()) <= 6


@pytest.mark.anyio
async def test_batch_summaries_keep_gaps_and_continue(desktop):
    msg = attach(
        desktop,
        file("image.gif", b"image"),
        file("bad.txt", b"\xff\x00"),
        file("notes.md", b"Deadline Friday"),
        file("icon.gif", b"icon"),
        file("banner.gif", b"banner"),
        file("badge.gif", b"badge"),
    )
    async with session(create_server()) as client:
        page = await client.call_tool("summarize_attachments", {"message_id": "B2"})
        assert not page.isError
        items = page.structuredContent["attachments"]
        assert [f["status"] for f in items] == [
            "skipped",
            "unavailable",
            "read",
            "skipped",
            "skipped",
        ]
        assert items[2]["summary"] == "Deadline Friday" and "text" not in items[2]
        assert page.structuredContent["next_offset"] == 5
    last = cli.run(cli.parser().parse_args(["summarize-attachments", "B2", "--offset", "5"]))
    assert last["attachments"][0]["index"] == 6 and last["next_offset"] is None
    assert msg.UnRead and not desktop.submitted


def test_protected_or_invalid_input_never_reaches_native(monkeypatch):
    def unexpected(*args):
        pytest.fail("Native readers only accept already readable text")

    monkeypatch.setattr(attachments.text_readers, "compare", unexpected)
    for data in (b"<## NASCA DRM FILE - VER1.00 ##>fixture", b"not\x00text"):
        with pytest.raises(MailError):
            attachments.process("example.md", data)
