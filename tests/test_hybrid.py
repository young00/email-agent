import struct
import zlib
from concurrent.futures import ThreadPoolExecutor
from io import BytesIO

import pytest
from openpyxl import Workbook

from email_agent import attachments, images, worker
from email_agent.mail import MailError


def _png():
    def chunk(kind, data):
        return (
            struct.pack(">I", len(data)) + kind + data + struct.pack(">I", zlib.crc32(kind + data))
        )

    return (
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", struct.pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0))
        + chunk(b"IDAT", zlib.compress(b"\0\xff\0\0"))
        + chunk(b"IEND", b"")
    )


def test_reuse_pagination_and_recovery():
    book = Workbook()
    book.active.append(["Order", "Status"])
    book.active.append([1, "Approved"])
    raw = BytesIO()
    book.save(raw)
    book.close()
    data = raw.getvalue()
    summary = attachments.process("a.XLSX", data)
    assert summary["engine"] == "rust" and "Approved (1)" in summary["summary"]
    proc = worker.reader._child
    with pytest.raises(MailError):
        attachments.process("b.xlsx", b"corrupt")
    page = attachments.process("a.xlsx", data, 0)
    assert "Approved" in page["text"] and page["next_offset"] is None
    assert worker.reader._child is proc
    assert "sheets" not in page and "text" not in summary
    proc.kill()
    proc.wait()
    assert attachments.process("next.md", b"Next", 0)["text"] == "Next"
    assert worker.reader._child is not proc


def test_concurrent_requests_are_isolated():
    inputs = [f"Message {i}\nwith a second line" for i in range(8)]

    def read(text):
        return attachments.process("a.txt", text.encode(), 0)["text"]

    with ThreadPoolExecutor(4) as pool:
        assert list(pool.map(read, inputs)) == inputs


def test_timeout_discards_worker_and_restarts(monkeypatch):
    reader = worker.Reader()
    try:
        with monkeypatch.context() as m:
            m.setattr(worker, "TIMEOUT", 0.001)
            with pytest.raises(MailError, match="exceeded"):
                reader.request(".csv", b"name,status", 0)
        assert reader._child is None
        assert reader.request(".txt", b"OK", 0)["text"] == "OK"
    finally:
        reader.close()


def test_protection_and_limits_checked_before_dispatch(monkeypatch):
    def unexpected(*_args):
        pytest.fail("payload reached a parser")

    monkeypatch.setattr(worker.reader, "request", unexpected)
    for suffix in (".png", ".xlsx", ".pdf"):
        with pytest.raises(MailError, match="NASCA"):
            attachments.process("a" + suffix, b"<## NASCA DRM FILE")
    monkeypatch.setattr(attachments, "MAX_BYTES", 2)
    for data in (b"", b"123"):
        with pytest.raises(MailError, match="limit"):
            attachments.process("x.png", data)


@pytest.mark.skipif(not images.available(), reason="Optional Windows C++ module not installed")
def test_cpp_decodes_png_and_reports_ocr_gap():
    raw = _png()
    result = attachments.process("one.png", raw)
    assert result["engine"] == "cpp"
    assert result["image"]["width"] == result["image"]["height"] == 1
    assert result["image"]["rgb_fnv1a"] == "f921091be4163e9e"
    assert result["image"]["ocr"] in ("no_text", "unavailable")
    assert result["truncated"] and result["warning"]
    assert attachments.process("one.png", raw, 0)["text"] == ""
    for name, bad in (("x.jpg", raw), ("x.png", raw[:-12])):
        with pytest.raises(MailError):
            attachments.process(name, bad)
