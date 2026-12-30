"""Validation and presentation shared by the CLI and Codex tools."""

import unicodedata
from dataclasses import dataclass

from email_validator import EmailNotValidError, validate_email


class MailError(Exception):
    """An error that is safe to show to the caller."""


def _unsafe(text: str) -> bool:
    # Prevent escape sequences, header injection and hidden direction overrides in reviews.
    return any(
        unicodedata.category(c) in {"Cc", "Zl", "Zp"}
        or unicodedata.bidirectional(c)
        in {"LRE", "RLE", "LRO", "RLO", "PDF", "LRI", "RLI", "FSI", "PDI"}
        for c in text
    )


@dataclass(frozen=True)
class Outgoing:
    to: tuple[str, ...]
    subject: str
    body: str

    @classmethod
    def prepare(cls, to: list[str], subject: str, body: str) -> "Outgoing":
        if not 1 <= len(to) <= 10:
            raise MailError("Specify 1–10 recipient addresses.")
        try:
            addresses = tuple(
                validate_email(addr, check_deliverability=False, allow_smtputf8=False).ascii_email
                for addr in to
            )
        except EmailNotValidError:
            raise MailError(
                "Use plain email addresses, one per entry, without display names."
            ) from None
        if len({a.casefold() for a in addresses}) != len(addresses):
            raise MailError("Remove duplicate recipients.")
        if not subject.strip() or len(subject) > 255 or _unsafe(subject):
            raise MailError("Use a nonempty single-line subject of up to 255 characters.")
        body = body.replace("\r\n", "\n")
        if (
            not body.strip()
            or len(body) > 10000
            or _unsafe(body.replace("\n", "").replace("\t", ""))
        ):
            raise MailError("Use plain text of 1–10,000 characters without control sequences.")
        return cls(addresses, subject, body)

    def preview(self, sender: str) -> str:
        return (
            f"From account: {sender}\nTo: {', '.join(self.to)}\n"
            f"Subject: {self.subject}\n\n{self.body}\n\n— End of message —"
        )
