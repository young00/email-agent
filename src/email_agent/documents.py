"""Extract document text without starting Office or resolving external references."""

import re
from io import BytesIO, StringIO
from zipfile import ZipFile

from defusedxml import ElementTree as xml
from pypdf import PdfReader

from .mail import MailError

MAX_CHARS = 500_000
MAX_PAGES = 250


def _paragraphs(stream):
    # Read runs in order, including table cells. Local names support both strict
    # and transitional Office namespaces. Ignore field codes, images and links.
    parts = []
    for _, node in xml.iterparse(stream, forbid_dtd=True):
        name = node.tag.rsplit("}", 1)[-1]
        if name == "t" and node.text:
            parts.append(node.text)
        elif name == "tab":
            parts.append("\t")
        elif name in {"br", "cr"}:
            parts.append("\n")
        elif name == "p":
            yield "".join(parts).strip()
            parts.clear()
        node.clear()


def _slides(archive):
    # Slide part numbers need not follow the order shown to the presenter.
    rels = xml.fromstring(archive.read("ppt/_rels/presentation.xml.rels"), forbid_dtd=True)
    targets = {
        rel.get("Id"): rel.get("Target", "")
        for rel in rels
        if rel.get("Type", "").endswith("/slide")
        and rel.get("TargetMode", "Internal") == "Internal"
    }
    presentation = xml.fromstring(archive.read("ppt/presentation.xml"), forbid_dtd=True)
    for slide in presentation.findall("./{*}sldIdLst/{*}sldId"):
        rid = next(key for key in slide.attrib if key.endswith("}id"))
        target = targets.get(slide.get(rid), "").removeprefix("/ppt/")
        if not re.fullmatch(r"slides/[^/\\:]+\.xml", target):
            raise MailError("Missing or unsupported PowerPoint slide reference.")
        yield "ppt/" + target


def _sections(data, suffix, info):
    if suffix == ".pdf":
        reader = PdfReader(BytesIO(data))
        if reader.is_encrypted:
            raise MailError("Encrypted PDF. Check access in the approved viewer.")
        info["pages"] = len(reader.pages)
        info["truncated"] = info["pages"] > MAX_PAGES
        for index in range(min(info["pages"], MAX_PAGES)):
            yield reader.pages[index].extract_text()
        return

    # The caller checks the Office ZIP size and members before dispatch.
    with ZipFile(BytesIO(data)) as archive:
        if suffix == ".docx":
            with archive.open("word/document.xml") as stream:
                yield from _paragraphs(stream)
            return
        names = list(_slides(archive))
        info["slides"] = len(names)
        info["truncated"] = len(names) > MAX_PAGES
        for name in names[:MAX_PAGES]:
            with archive.open(name) as stream:
                yield "\n".join(filter(None, _paragraphs(stream)))


def read_document(data: bytes, suffix: str) -> tuple[str, dict]:
    """Return bounded, source-labelled text and counts for the inspected sections."""
    label = {".pdf": "Page", ".docx": "Paragraph", ".pptx": "Slide"}.get(suffix)
    if not label:
        raise MailError("Unsupported document type.")
    unit = label.lower() + "s"
    info = {"truncated": False, unit + "_read": 0, unit + "_without_text": 0}
    out = StringIO()
    try:
        for number, text in enumerate(_sections(data, suffix, info), 1):
            info[unit + "_read"] = number
            if not text.strip():
                info[unit + "_without_text"] += 1
                continue
            block = f"[{label} {number}] {text.strip()}\n"
            remaining = MAX_CHARS - out.tell()
            out.write(block[:remaining])
            if len(block) > remaining:
                info["truncated"] = True
                break
    except MailError:
        raise
    except Exception:  # noqa: BLE001 - parser errors vary by document format
        # Parser exceptions can contain private document text or XML.
        raise MailError("Cannot read this document. It may be damaged or protected.") from None
    if not out.tell():
        raise MailError("No readable text found. Scans and image-only pages may require OCR.")
    if label != "Paragraph" and info[unit + "_without_text"]:
        info["warning"] = f"Some {unit} have no extractable text. Images were not read."
    return out.getvalue().rstrip(), info
