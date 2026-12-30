"""One bounded reader process per host. Only the private pipe carries file data."""

import atexit
import json
import os
import subprocess
import sys
import threading
from contextlib import ExitStack, suppress

from .mail import MailError

TIMEOUT = 30
MAX_RESPONSE = 8 * 1024**2
RECYCLE_AFTER = 100


def _start():
    executable = sys.executable
    env = None
    if sys.platform == "win32" and sys.prefix != sys.base_prefix:
        # As in multiprocessing.spawn on Windows, target the interpreter directly.
        # Killing a venv launcher on timeout can leave its child holding the pipe.
        executable = sys._base_executable
        env = {**os.environ, "__PYVENV_LAUNCHER__": sys.executable}
    return subprocess.Popen(
        [executable, "-I", "-m", "email_agent.worker"],
        stdin=subprocess.PIPE,
        stdout=subprocess.PIPE,
        stderr=subprocess.DEVNULL,
        env=env,
    )


class Reader:
    def __init__(self):
        self._lock = threading.Lock()
        self._child = None
        self._requests = 0

    def _stop(self, *, graceful=False):
        child, self._child = self._child, None
        if child is not None:
            if graceful:
                with suppress(BrokenPipeError, subprocess.TimeoutExpired):
                    child.stdin.close()
                    child.wait(timeout=1)
            if child.poll() is None:
                child.kill()
            child.wait()
            with suppress(BrokenPipeError):
                child.stdin.close()
            child.stdout.close()

    def close(self):
        with self._lock:
            self._stop(graceful=True)

    def request(self, suffix, data, offset):
        # The lock covers the whole exchange so concurrent MCP calls cannot mix replies.
        with self._lock:
            try:
                if self._child is None or self._child.poll() is not None:
                    self._stop()
                    self._child = _start()
                    self._requests = 0
                result = self._exchange(self._child, suffix, data, offset)
                self._requests += 1
                if self._requests >= RECYCLE_AFTER:
                    self._stop(graceful=True)
                return result
            except (OSError, ValueError, TypeError, subprocess.SubprocessError):
                self._stop()
                raise MailError("Attachment parser failed or exceeded its memory limit.") from None
            except BaseException:
                self._stop()
                raise

    @staticmethod
    def _exchange(child, suffix, data, offset):
        expired = threading.Event()

        def abort():
            expired.set()
            child.kill()

        timer = threading.Timer(TIMEOUT, abort)
        timer.daemon = True
        timer.start()
        try:
            position = "-" if offset is None else str(offset)
            child.stdin.write(f"{suffix} {position} {len(data)}\n".encode("ascii"))
            child.stdin.write(data)
            child.stdin.flush()
            line = child.stdout.readline(MAX_RESPONSE + 1)
        finally:
            timer.cancel()
            timer.join()
            if expired.is_set():
                raise MailError(f"Attachment parsing exceeded {TIMEOUT} seconds.") from None
        if len(line) > MAX_RESPONSE or not line.endswith(b"\n"):
            raise ValueError("Invalid frame")
        result = json.loads(line)
        if not isinstance(result, dict):
            raise TypeError("Invalid response")
        return result


def serve(resources):
    from . import attachments, images

    _job = attachments._limit_memory()
    stream = sys.stdin.buffer
    image_session = False
    while header := stream.readline(128):
        if not header.endswith(b"\n"):
            return
        suffix, position, size = header.decode("ascii").split()
        size = int(size)
        if suffix not in attachments.SUPPORTED or not 0 < size <= attachments.MAX_BYTES:
            return
        data = stream.read(size)
        if len(data) != size:
            return
        try:
            offset = None if position == "-" else int(position)
            if suffix in images.SUFFIXES and not image_session:
                resources.enter_context(images.session())
                image_session = True
            result = attachments._parse(suffix, data, offset)
        except MailError as error:
            result = {"error": str(error)}
        except Exception:  # noqa: BLE001 - file parser diagnostics may contain private data.
            result = {"error": "File unreadable. Check its format, protection or resource limits."}
        del data
        line = json.dumps(result, ensure_ascii=True, separators=(",", ":")).encode("ascii")
        del result
        if len(line) >= MAX_RESPONSE:
            return
        sys.stdout.buffer.write(line + b"\n")
        sys.stdout.buffer.flush()
        del line


if __name__ == "__main__":
    with ExitStack() as stack:
        serve(stack)
else:
    reader = Reader()
    atexit.register(reader.close)
