import hashlib
import json
import subprocess
from io import BytesIO

import pytest

from email_agent import install_image as installer

DATA = b"sample DLL"
SHA256 = hashlib.sha256(DATA).hexdigest()


@pytest.fixture
def target(tmp_path, monkeypatch):
    def download(url, *, timeout):
        assert url == f"{installer.DOWNLOADS}/test-tag/email-agent-image.dll"
        assert timeout > 0
        response = BytesIO(DATA)
        response.geturl = lambda: "https://release-assets.githubusercontent.com/asset"
        return response

    monkeypatch.setattr(installer, "urlopen", download)
    monkeypatch.setattr(installer, "_check_load", lambda _: pytest.fail("unexpected load"))
    return tmp_path / "email-agent-image.dll"


def test_installs_verified_dll_and_reuses_it_offline(target, monkeypatch):
    checked = []
    monkeypatch.setattr(installer, "_check_load", lambda path: checked.append(path.read_bytes()))
    installer.install(target, "test-tag", SHA256)
    assert target.read_bytes() == DATA
    monkeypatch.setattr(installer, "urlopen", lambda *a, **kw: pytest.fail("unexpected download"))
    installer.install(target, "test-tag", SHA256)
    assert checked == [DATA, DATA]


def test_rejects_wrong_checksum_before_loading(target):
    with pytest.raises(ValueError, match="SHA-256"):
        installer.install(target, "test-tag", "0" * 64)
    assert not target.exists()


def test_failed_load_preserves_original_and_cleans_staging(target, monkeypatch):
    target.write_bytes(b"existing")

    def fail(path):
        assert path != target and path.read_bytes() == DATA
        raise subprocess.CalledProcessError(1, "load")

    monkeypatch.setattr(installer, "_check_load", fail)
    with pytest.raises(subprocess.CalledProcessError):
        installer.install(target, "test-tag", SHA256)
    assert target.read_bytes() == b"existing"
    assert list(target.parent.iterdir()) == [target]


def test_network_error_allows_source_fallback(target, monkeypatch):
    def offline(*args, **kwargs):
        raise TimeoutError

    monkeypatch.setattr(installer.sysconfig, "get_platform", lambda: "win-amd64")
    monkeypatch.setattr(installer.sys, "prefix", str(target.parent))
    monkeypatch.setattr(installer.images, "LIBRARY", target)
    monkeypatch.setattr(installer, "urlopen", offline)
    assert installer.main() == 1
    assert not target.exists()


def test_incompatible_python_skips_download_and_x64_build(monkeypatch):
    monkeypatch.setattr(installer.sysconfig, "get_platform", lambda: "win32")
    monkeypatch.setattr(installer, "install", lambda *a: pytest.fail("unexpected install"))
    assert installer.main() == 2


def test_release_pin_is_packaged():
    pin = json.loads(installer.RELEASE.read_text(encoding="utf-8"))
    assert pin["tag"].startswith("image-reader-v")
    assert len(bytes.fromhex(pin["sha256"])) == 32
    assert pin["run_id"] > 0
