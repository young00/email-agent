"""Local Windows image decoding and optional text recognition in the reader process."""

import ctypes
import sys
from contextlib import contextmanager
from functools import lru_cache
from pathlib import Path

from .mail import MailError

SUFFIXES = {".png", ".jpg", ".jpeg"}
LIBRARY = Path(sys.prefix) / "Scripts" / "email-agent-image.dll"


def available():
    return sys.platform == "win32" and LIBRARY.is_file()


@lru_cache(maxsize=1)
def _library():
    if not available():
        raise MailError("The Windows image reader is not installed.")
    try:
        # Resolve dependencies only beside the installed DLL or in System32.
        lib = ctypes.CDLL(str(LIBRARY), winmode=0x100 | 0x800)
        func = lib.read_image
        lib.start_image_reader.argtypes = []
        lib.start_image_reader.restype = ctypes.c_int
        lib.stop_image_reader.argtypes = []
        lib.stop_image_reader.restype = None
    except (AttributeError, OSError):
        raise MailError("Cannot load the Windows image reader. Rebuild it for this PC.") from None
    u32 = ctypes.c_uint32
    func.argtypes = [
        ctypes.c_char_p,
        u32,
        ctypes.c_int,
        ctypes.POINTER(u32),
        ctypes.POINTER(u32),
        ctypes.POINTER(ctypes.c_uint64),
        ctypes.POINTER(ctypes.c_wchar),
        u32,
    ]
    func.restype = ctypes.c_int
    return lib


@contextmanager
def session():
    """Keep the local recognizer on the worker thread until the pipe closes."""
    lib = _library()
    started = lib.start_image_reader() == 0
    try:
        yield
    finally:
        if started:
            lib.stop_image_reader()


def read_image(data, suffix, max_text, *, ocr=True):
    png = suffix == ".png"
    if not data.startswith(b"\x89PNG\r\n\x1a\n" if png else b"\xff\xd8\xff"):
        raise MailError("Image content does not match its file type.")
    width, height, checksum = ctypes.c_uint32(), ctypes.c_uint32(), ctypes.c_uint64()
    text = ctypes.create_unicode_buffer(max_text + 1 if ocr else 1)
    code = _library().read_image(
        data,
        len(data),
        int(ocr),
        ctypes.byref(width),
        ctypes.byref(height),
        ctypes.byref(checksum),
        text,
        len(text),
    )
    if code not in (0, 1):
        raise MailError("Cannot decode this image within the image reader limits.")
    value = text.value.strip() if code == 0 else ""
    info = {
        "engine": "cpp",
        "image": {
            "width": width.value,
            "height": height.value,
            "format": "PNG" if png else "JPEG",
            "ocr": "read" if value else "unavailable" if code else "no_text",
            "rgb_fnv1a": f"{checksum.value:016x}",
        },
        "truncated": not bool(value),
    }
    if value:
        info["warning"] = "OCR can miss or misread text. Verify important details in the image."
    else:
        info["warning"] = (
            "Image decoded. Local OCR unavailable." if code else "No text recognized in the image."
        )
    return value, info
