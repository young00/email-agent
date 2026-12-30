"""Route attachments to local parsers inside a reusable, resource-limited process."""

import re
import sys
from io import BytesIO
from zipfile import ZipFile

from . import images, text_readers
from .mail import MailError

MAX_BYTES = 15 * 1024**2
MAX_TEXT = 500_000
PAGE = 12_000
TABLES = {".xls", ".xlsx", ".xlsm", ".csv", ".tsv"}
DOCUMENTS = {".pdf", ".docx", ".pptx"}
SUPPORTED = TABLES | DOCUMENTS | images.SUFFIXES | {".txt", ".md"}


def suffix_for(name):
    suffix = "." + name.rpartition(".")[2].lower()
    return suffix if "." in name and suffix in SUPPORTED else None


def _check_office(data):
    # Do not extract the archive to disk. Bound the package before parsing XML.
    with ZipFile(BytesIO(data)) as archive:
        files = archive.infolist()
        if len(files) > 4096 or sum(f.file_size for f in files) > 100 * 1024**2:
            raise MailError("Office archive exceeds the expansion or entry limit.")
        if any(f.flag_bits & 1 for f in files):
            raise MailError("Encrypted Office files cannot be read.")
        if any(
            f.filename.startswith("/") or "\\" in f.filename or ".." in f.filename.split("/")
            for f in files
        ):
            raise MailError("Invalid Office archive paths.")


def _highlights(text):
    """Select source lines, favoring concrete actions, decisions, dates and figures."""
    action = re.compile(
        r"\b(?:due|deadline|must|please|action|submit|sign|owner|required|approved|rejected|"
        r"pending|overdue|completed?|decisions?|risk|total|target|forecast|variance|"
        r"next steps?|follow[- ]up|assigned|approval|open items?)\b",
        re.IGNORECASE,
    )
    lines = {}
    section = ""
    for line in text.splitlines():
        line = " ".join(line.split())
        if line.startswith("#"):
            section = line.strip("# *")
            continue
        if len(line) < 4 or not any(c.isalnum() for c in line):
            continue
        # Keep source labels for reference but don't rank their numbers as evidence.
        parts = [line] if line.startswith("|") else re.split(r"(?<=[.!?])\s+", line)
        for part in parts:
            body = re.sub(r"^\[(?:Page|Slide|Paragraph) \d+\]\s*", "", part)
            key = " ".join(re.findall(r"\w+", body.casefold()))
            if len(key) < 4 or key in lines:
                continue
            score = 3 * bool(action.search(body)) + bool(re.search(r"\d", body))
            lines[key] = (score, len(lines), section, part)
    # Include context such as "Proposed actions" for Markdown meeting notes.
    selected = []
    sections = set()
    for row in sorted(lines.values(), key=lambda row: -row[0]):
        if row[2] and row[2] in sections:
            continue
        selected.append(row)
        sections.add(row[2])
        if len(selected) == 6:
            break
    if len(selected) < 6:
        remaining = [r for r in lines.values() if r not in selected]
        selected += sorted(remaining, key=lambda row: -row[0])[: 6 - len(selected)]
    highlights = []
    for _, _, heading, part in sorted(selected, key=lambda row: row[1]):
        line = f"{heading[:80]} — {part}" if heading else part
        highlights.append(line if len(line) <= 280 else line[:277] + "...")
    return "\n".join(highlights)


def _extract(data, suffix):
    if suffix in {".xlsx", ".xlsm", ".docx", ".pptx"}:
        _check_office(data)
    if suffix in TABLES:
        from .tables import read_table

        return read_table(data, suffix)
    if suffix in images.SUFFIXES:
        text, details = images.read_image(data, suffix, MAX_TEXT)
        if not text:
            img = details["image"]
            details["summary"] = f"{img['format']} image, {img['width']} × {img['height']} pixels."
            return "", details
    elif suffix in DOCUMENTS:
        from .documents import read_document

        text, details = read_document(data, suffix)
    elif suffix in {".txt", ".md"}:
        encoding = "utf-16" if data.startswith((b"\xff\xfe", b"\xfe\xff")) else "utf-8-sig"
        decoded = data.decode(encoding)
        if "\0" in decoded or not decoded.strip():
            raise MailError("No readable plain text in this file.")
        text, details = decoded[:MAX_TEXT], {"truncated": len(decoded) > MAX_TEXT}
    else:
        raise MailError("Unsupported file format.")
    details["summary"] = _highlights(text) or text[:280]
    return text, details


def _limit_memory():
    limit = 512 * 1024**2
    if sys.platform == "win32":
        import win32api
        import win32job

        job = win32job.CreateJobObject(None, "")
        kind = win32job.JobObjectExtendedLimitInformation
        info = win32job.QueryInformationJobObject(job, kind)
        info["BasicLimitInformation"]["LimitFlags"] |= win32job.JOB_OBJECT_LIMIT_PROCESS_MEMORY
        info["ProcessMemoryLimit"] = limit
        win32job.SetInformationJobObject(job, kind, info)
        win32job.AssignProcessToJobObject(job, win32api.GetCurrentProcess())
        return job  # Keep the handle alive until parsing finishes.
    if sys.platform.startswith("linux"):
        import resource

        resource.setrlimit(resource.RLIMIT_AS, (limit, limit))


def _validate(data, offset):
    if not 0 < len(data) <= MAX_BYTES:
        raise MailError("Attachment is empty or exceeds the 15 MiB limit.")
    if offset is not None and (type(offset) is not int or offset < 0):
        raise MailError("Choose a nonnegative offset.")
    if data.startswith(b"<## NASCA DRM FILE"):
        raise MailError(
            "NASCA DRM protects this attachment. No content was read. "
            "Use the approved company viewer."
        )


def _parse(suffix, data, offset):
    """Only send a summary or a single page back through the pipe."""
    _validate(data, offset)
    text, result = _extract(data, suffix)
    result.setdefault("engine", "python")
    if offset is None:
        if suffix in {".md", ".txt"} and not result["truncated"]:
            result["_comparison_text"] = text
        return {**result, "characters": len(text)}
    end = offset + PAGE
    return {
        **{k: v for k, v in result.items() if k not in {"summary", "sheets"}},
        "text": text[offset:end],
        "characters": len(text),
        "next_offset": end if end < len(text) else None,
    }


def process(filename, data, offset=None):
    """None requests a local summary. A character offset requests a text page."""
    from .worker import reader

    suffix = suffix_for(filename)
    if not suffix:
        raise MailError("Unsupported file format.")
    _validate(data, offset)
    position = min(MAX_TEXT, offset) if offset is not None else None
    result = reader.request(suffix, data, position)
    if "error" in result:
        raise MailError(result["error"])
    if "_comparison_text" in result:
        result["readers"] = text_readers.compare(data, result.pop("_comparison_text"))
    return result
