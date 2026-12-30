"""Compare plain UTF-8 text with optional local readers without passing filenames."""

import subprocess
import sys
from pathlib import Path


def _executable(language):
    directory = "Scripts" if sys.platform == "win32" else "bin"
    extension = ".exe" if sys.platform == "win32" else ""
    return Path(sys.prefix) / directory / f"email-agent-text-{language}{extension}"


def compare(data, text):
    """Only compare a complete, already-readable UTF-8 attachment to the Python result."""
    expected = text.encode("utf-8")
    if data.removeprefix(b"\xef\xbb\xbf") != expected:
        return {"python": {"characters": len(text)}, "comparison": "requires_utf8"}
    results = {"python": {"characters": len(text)}}
    for language in ("rust", "cpp"):
        executable = _executable(language)
        if not executable.is_file():
            results[language] = {"status": "not_installed"}
            continue
        try:
            output = subprocess.run(
                [str(executable)],
                input=data,
                stdout=subprocess.PIPE,
                stderr=subprocess.DEVNULL,
                timeout=15,
                check=True,
            ).stdout
            results[language] = {
                "characters": len(output.decode("utf-8")),
                "matches_python": output == expected,
            }
        except (OSError, subprocess.SubprocessError, UnicodeError):
            results[language] = {"status": "failed"}
    return results
