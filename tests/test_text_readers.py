import subprocess

import pytest

from email_agent import text_readers


def test_no_native_installation_required(tmp_path, monkeypatch):
    monkeypatch.setattr(text_readers, "_executable", lambda name: tmp_path / name)
    result = text_readers.compare(b"Hello", "Hello")
    assert result["python"]["characters"] == 5
    assert result["cpp"]["status"] == result["rust"]["status"] == "not_installed"
    assert text_readers.compare("Hello".encode("utf-16"), "Hello")["comparison"] == "requires_utf8"


def test_differences_and_process_errors_are_visible(tmp_path, monkeypatch):
    def fake(command, **kwargs):
        assert kwargs["input"] == b"Test"
        if command[0] == str(tmp_path / "rust"):
            return subprocess.CompletedProcess(command, 0, stdout=b"Tast")
        raise subprocess.TimeoutExpired(command, 15)

    for name in ("cpp", "rust"):
        (tmp_path / name).touch()
    monkeypatch.setattr(text_readers, "_executable", lambda name: tmp_path / name)
    monkeypatch.setattr(subprocess, "run", fake)
    result = text_readers.compare(b"Test", "Test")
    assert not result["rust"]["matches_python"]
    assert result["cpp"]["status"] == "failed"


@pytest.mark.parametrize("language", ["rust", "cpp"])
def test_installed_readers(language):
    binary = text_readers._executable(language)
    if not binary.is_file():
        pytest.skip("Optional native reader is not installed")
    text = "Title\r\n你好 — ≥ 10% · 📧\n".encode()
    for data in (text, b"\xef\xbb\xbf" + text):
        run = subprocess.run([str(binary)], input=data, capture_output=True, check=True, timeout=15)
        assert run.stdout == text
    for bad in (
        b"",
        b"  \r\n",
        b"\xc0\x80",
        b"\xed\xa0\x80",
        b"x\0y",
        b"\xf4\x90\x80\x80",
        b"a" * 2_000_004,
    ):
        run = subprocess.run([str(binary)], input=bad, capture_output=True, check=False, timeout=15)
        assert run.returncode and not run.stdout and not run.stderr
