"""Install the pinned Windows image reader without a local C++ toolchain."""

import hashlib
import json
import subprocess
import sys
import sysconfig
import tempfile
from http.client import HTTPException
from pathlib import Path
from urllib.request import urlopen

from . import images

RELEASE = Path(__file__).with_name("image_release.json")
DOWNLOADS = "https://github.com/young00/email-agent/releases/download"
MAX_BYTES = 4 * 1024 * 1024


def _check_load(path):
    # The child exits before replacement so Windows releases its DLL handle.
    subprocess.run(
        [
            sys.executable,
            "-I",
            "-c",
            (
                "import sys; from pathlib import Path; from email_agent import images; "
                "images.LIBRARY = Path(sys.argv[1]); images._library()"
            ),
            str(path),
        ],
        timeout=20,
        check=True,
    )


def install(destination, tag, sha256):
    if (
        destination.is_file()
        and destination.stat().st_size <= MAX_BYTES
        and hashlib.sha256(destination.read_bytes()).hexdigest() == sha256
    ):
        _check_load(destination)
        print(f"Verified installed image reader {tag}.")
        return

    print(f"Downloading image reader {tag} for Windows x64...")
    with urlopen(f"{DOWNLOADS}/{tag}/email-agent-image.dll", timeout=20) as response:
        if not response.geturl().startswith("https://"):
            raise ValueError("Expected an HTTPS download.")
        data = response.read(MAX_BYTES + 1)
    if len(data) > MAX_BYTES or hashlib.sha256(data).hexdigest() != sha256:
        raise ValueError("Image reader SHA-256 mismatch. Download rejected.")

    with tempfile.TemporaryDirectory(dir=destination.parent) as folder:
        staged = Path(folder) / destination.name
        staged.write_bytes(data)
        _check_load(staged)
        staged.replace(destination)
    print(f"Installed image reader {tag} and verified its SHA-256 checksum.")


def main():
    if sysconfig.get_platform() != "win-amd64" or sys.prefix == sys.base_prefix:
        print("Optional image support requires a Windows x64 Python virtual environment.")
        return 2
    try:
        pin = json.loads(RELEASE.read_text(encoding="utf-8"))
        install(images.LIBRARY, pin["tag"], pin["sha256"])
    except (OSError, HTTPException, ValueError, KeyError, subprocess.SubprocessError) as exc:
        print(f"Could not install the precompiled image reader. {exc}")
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
