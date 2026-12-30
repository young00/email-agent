"""Render a page of attachment summaries without reading files or opening links."""

import ntpath
import re


def _literal(value: str) -> str:
    # Code spans suppress HTML, links and autolinks. A longer delimiter keeps
    # backticks in untrusted text from closing the span early.
    text = " ".join(value.split())
    text = "".join(c for c in text if c.isprintable())
    ticks = "`" * (1 + max(map(len, re.findall(r"`+", text)), default=0))
    pad = " " if text.startswith("`") or text.endswith("`") else ""
    return f"{ticks}{pad}{text}{pad}{ticks}" if text else ""


def render_summaries(batch: dict) -> str:
    """Format one summarize_attachments result, preserving gaps and pagination."""
    blocks = ["# Attachment summaries"]
    for file in batch.get("attachments", []):
        name = ntpath.basename(file.get("filename") or "")
        index = file.get("index")
        prefix = f"{index}. " if isinstance(index, int) else ""
        blocks.append(f"## {prefix}{_literal(name) or 'Unnamed attachment'}")
        status = file.get("status")
        if status not in ("read", "partial", "skipped", "unavailable"):
            status = "unavailable"

        details = [f"**{status.capitalize()}**"]
        if file.get("engine"):
            details.append(_literal(file["engine"]))
        image = file.get("image") or {}
        width, height = image.get("width"), image.get("height")
        if isinstance(width, int) and isinstance(height, int):
            details.append(f"{width} × {height} px")
        if image.get("ocr") == "read":
            details.append("Text recognized by OCR")
        blocks.append(" · ".join(details))

        if status in ("read", "partial"):
            for line in (file.get("summary") or "").splitlines():
                if line.strip():
                    blocks.append(_literal(line))
        elif file.get("reason"):
            blocks.append(_literal(file["reason"]))
        if file.get("warning"):
            blocks.append("**Warning** " + _literal(file["warning"]))

    if not batch.get("attachments"):
        blocks.append("No attachments on this page.")
    offset = batch.get("next_offset")
    if isinstance(offset, int):
        blocks.append(f"More attachments are available. Continue with offset {offset}.")
    return "\n\n".join(blocks) + "\n"
