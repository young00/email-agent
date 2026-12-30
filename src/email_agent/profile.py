"""Local account selection. Outlook retains all credentials."""

from pathlib import Path
from uuid import UUID, uuid4

from pydantic import BaseModel, ConfigDict, Field

from .mail import MailError

PATH = Path.home() / ".email-agent" / "profile.json"


class Profile(BaseModel):
    model_config = ConfigDict(frozen=True, strict=True)
    account: str = Field(min_length=1)
    store_id: str = Field(min_length=1)
    enable_send: bool = False
    revision: UUID = Field(default_factory=uuid4)

    def require_send(self):
        if not self.enable_send:
            raise MailError("Read-only mode. Run email-agent setup --enable-send on your PC first.")

    def save(self):
        PATH.parent.mkdir(mode=0o700, exist_ok=True, parents=True)
        temp = PATH.with_suffix(".tmp")
        temp.write_text(self.model_dump_json(), encoding="utf-8")
        temp.replace(PATH)


def load() -> Profile:
    try:
        return Profile.model_validate_json(PATH.read_bytes())
    except (ValueError, OSError):
        raise MailError("Run email-agent setup in Windows with Classic Outlook open.") from None
