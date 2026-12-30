"""Classic Outlook Object Model. COM references never leave the calling thread."""

import re
import sys
import tempfile
import threading
from collections import Counter
from pathlib import Path

from . import attachments, images, profile
from .mail import MailError, Outgoing
from .profile import Profile

OL_POP3 = 2
OL_MAIL = 43
OL_MAIL_ITEM = 0
OL_FORMAT_PLAIN = 1
OL_TO = 1
OL_BY_VALUE = 1
FOLDERS = {"inbox": 6, "sentitems": 5}
CHUNK = 12000
_LOCK = threading.Lock()
_PARSERS = threading.BoundedSemaphore(2)


def on_desktop(operation):
    """Use one STA operation at a time, including when called from an MCP worker."""
    if sys.platform != "win32":
        raise MailError("Run this on the Windows desktop where Classic Outlook is installed.")
    try:
        import pythoncom
        import win32com.client
    except ImportError:
        raise MailError("Install pywin32 by running setup.cmd again.") from None

    with _LOCK:
        pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)
        try:
            # Attach to the existing desktop session. Never start or quit Outlook.
            return operation(win32com.client.GetActiveObject("Outlook.Application"))
        except pythoncom.com_error:
            raise MailError(
                "Outlook COM failed. Open Classic Outlook as the same Windows user, "
                "check for security prompts, then verify the account, folder and item IDs."
            ) from None
        finally:
            pythoncom.CoUninitialize()


def _entries(collection):
    # Outlook collections are one-based.
    for index in range(1, collection.Count + 1):
        yield collection.Item(index)


def _pop_accounts(app):
    for account in _entries(app.Session.Accounts):
        if (
            account.AccountType == OL_POP3
            and account.SmtpAddress
            and account.DeliveryStore is not None
        ):
            yield account


def accounts():
    return on_desktop(
        lambda app: [
            Profile(account=a.SmtpAddress, store_id=a.DeliveryStore.StoreID)
            for a in _pop_accounts(app)
        ]
    )


def call(action, *args, expected=None):
    """Revalidate the configuration on the COM thread after any approval prompt."""

    current = profile.load()

    def invoke(app):
        if (expected is not None and expected != current) or profile.load() != current:
            raise MailError("Settings changed during review. Nothing sent. Review again.")
        return action(Mailbox(app, current), *args)

    return on_desktop(invoke)


def _identifier(value):
    if not re.fullmatch("[0-9a-fA-F]{1,8192}", value):
        raise MailError("Use the EntryID returned by the folder or message list.")
    return value


def _header(item, folder):
    try:
        attachment_count = item.Attachments.Count
    except Exception:  # noqa: BLE001 - metadata access should not block reading mail
        attachment_count = None
    return {
        "id": item.EntryID,
        "folder": folder.FolderPath,
        "subject": item.Subject,
        "sender": item.SenderEmailAddress,
        "sender_name": item.SenderName,
        "to": item.To,
        "received": item.ReceivedTime.isoformat(),
        "unread": bool(item.UnRead),
        "attachment_count": attachment_count,
    }


def _attachment_info(file, index):
    name = file.FileName or ""
    size = file.Size
    reason = None
    if file.Type != OL_BY_VALUE:
        reason = "Only attached files are supported. Linked and embedded objects are skipped."
    elif not attachments.suffix_for(name):
        reason = "Unsupported file format."
    elif attachments.suffix_for(name) in images.SUFFIXES and not images.available():
        reason = "The Windows image reader is not installed."
    elif not 0 < size <= attachments.MAX_BYTES:
        reason = "Attachment is empty or exceeds the 15 MiB limit."
    return {
        "index": index,
        "filename": name,
        "size_bytes": size,
        "supported": reason is None,
        "reason": reason,
    }


def attachment_content(message_id, index, offset=None):
    """Release Outlook and its thread lock before starting the local parser."""
    if offset is not None and offset < 0:
        raise MailError("Choose a nonnegative offset.")
    with _PARSERS:
        info, data = call(Mailbox.attachment, message_id, index)
        result = attachments.process(info["filename"], data, offset)
    return {"message_id": message_id, **info, **result}


def summarize_attachments(message_id, offset=0):
    """One result per file, including skipped files, without exposing raw data."""
    if offset < 0:
        raise MailError("Choose a nonnegative offset.")
    files = call(Mailbox.list_attachments, message_id)["attachments"]
    results = []
    end = offset + 5
    for info in files[offset:end]:
        if not info["supported"]:
            results.append({**info, "status": "skipped"})
            continue
        try:
            result = attachment_content(message_id, info["index"])
        except MailError as error:
            reason = "Attachment could not be read."
            if "NASCA DRM" in str(error):
                reason = "NASCA DRM protected. Use the approved company viewer."
            results.append({**info, "status": "unavailable", "reason": reason})
            continue
        # Detailed tables are available through summarize_attachment on demand.
        result.pop("sheets", None)
        result.pop("message_id")
        results.append({**result, "status": "partial" if result["truncated"] else "read"})
    return {
        "message_id": message_id,
        "attachments": results,
        "next_offset": end if end < len(files) else None,
    }


def _body(item):
    try:
        text = item.Body
    except Exception:  # noqa: BLE001 - COM providers return different policy errors
        return None
    return text if isinstance(text, str) else None


def _filter(query):
    if not query.strip() or len(query) > 200 or not query.isprintable() or "%" in query:
        raise MailError("Use 1–200 printable search characters without % wildcards.")
    term = query.replace("'", "''")
    # MAPI subject, sender name, sender email and display To, in Unicode.
    fields = ("0037", "0C1A", "0C1F", "0E04")
    return "@SQL=" + " OR ".join(
        f"\"http://schemas.microsoft.com/mapi/proptag/0x{tag}001F\" LIKE '%{term}%'"
        for tag in fields
    )


def _bind_sender(item, account):
    # Outlook expects a COM property reference here. Some pywin32 wrappers use a
    # value assignment instead, which can silently leave the default account set.
    import pythoncom

    dispatch = item._oleobj_
    dispid = dispatch.GetIDsOfNames("SendUsingAccount")
    dispatch.Invoke(dispid, 0, pythoncom.DISPATCH_PROPERTYPUTREF, 0, account)


def _recipient_address(recipient):
    entry = recipient.AddressEntry
    if entry.Type == "SMTP":
        return entry.Address
    # PR_SMTP_ADDRESS for an address book entry.
    return recipient.PropertyAccessor.GetProperty(
        "http://schemas.microsoft.com/mapi/proptag/0x39FE001E"
    )


class Mailbox:
    def __init__(self, app, config: Profile):
        self.app = app
        self.config = config
        matches = [
            a
            for a in _pop_accounts(app)
            if a.SmtpAddress.casefold() == config.account.casefold()
            and a.DeliveryStore.StoreID == config.store_id
        ]
        if len(matches) != 1:
            raise MailError(
                "Selected POP3 account or delivery store changed. Run email-agent setup."
            )
        self.account = matches[0]
        self.store = self.account.DeliveryStore

    def check(self):
        inbox = self._folder("inbox")
        return {
            "account": self.config.account,
            "connected": True,
            "store": self.store.DisplayName,
            "inbox_items": inbox.Items.Count,
            "send_enabled": self.config.enable_send,
        }

    def _folder(self, name):
        if name in FOLDERS:
            folder = self.store.GetDefaultFolder(FOLDERS[name])
        else:
            folder = self.app.Session.GetFolderFromID(_identifier(name), self.store.StoreID)
        if (
            folder is None
            or folder.StoreID != self.store.StoreID
            or folder.DefaultItemType != OL_MAIL_ITEM
        ):
            raise MailError("Mail folder unavailable in this delivery store.")
        return folder

    def _folders(self):
        pending = [self.store.GetRootFolder()]
        while pending:
            folder = pending.pop()
            if folder.StoreID != self.store.StoreID:
                continue
            pending.extend(reversed(list(_entries(folder.Folders))))
            if folder.DefaultItemType == OL_MAIL_ITEM:
                yield folder

    def list_folders(self):
        return {"folders": [{"id": f.EntryID, "path": f.FolderPath} for f in self._folders()]}

    def list_messages(self, folder="inbox", limit=10, offset=0, unread_only=False):
        if not 1 <= limit <= 50 or offset < 0:
            raise MailError("Choose limit 1–50 and a nonnegative offset.")
        target = self._folder(folder)
        items = target.Items
        if unread_only:
            items = items.Restrict("[UnRead] = True")
        items.Sort("[SentOn]" if folder == "sentitems" else "[ReceivedTime]", True)
        messages = []
        count = items.Count
        while offset < count and len(messages) < limit:
            offset += 1
            item = items.Item(offset)
            if item.Class == OL_MAIL:
                messages.append(_header(item, target))
        return {"messages": messages, "next_offset": offset if offset < count else None}

    def search(self, query, limit=10):
        if not 1 <= limit <= 50:
            raise MailError("Choose limit 1–50.")
        restriction = _filter(query)
        results = {}
        skipped = []
        for folder in self._folders():
            try:
                items = folder.Items.Restrict(restriction)
                items.Sort("[ReceivedTime]", True)
                found = 0
                for item in _entries(items):
                    if item.Class == OL_MAIL:
                        results[item.EntryID] = _header(item, folder)
                        found += 1
                        if found == limit:
                            break
            except Exception:  # noqa: BLE001 - report unavailable PST folders instead of false negatives
                skipped.append(folder.FolderPath)
        ordered = sorted(results.values(), key=lambda m: m["received"], reverse=True)
        return {"messages": ordered[:limit], "incomplete_folders": skipped}

    def _item(self, message_id):
        item = self.app.Session.GetItemFromID(_identifier(message_id), self.store.StoreID)
        if item is None or item.Class != OL_MAIL or item.Parent.StoreID != self.store.StoreID:
            raise MailError("Message unavailable in this delivery store.")
        return item

    def probe(self, message_id=None):
        """Check Body without logging its value, reading selection or opening an inspector."""
        if message_id:
            item = self._item(message_id)
        else:
            items = self._folder("inbox").Items
            items.Sort("[ReceivedTime]", True)
            item = next((m for m in _entries(items) if m.Class == OL_MAIL), None)
            if item is None:
                return {"body_access": "no_mail_in_inbox"}
        text = _body(item)
        if text is None:
            return {"body_access": "unavailable"}
        return {"body_access": "text" if text.strip() else "empty", "characters": len(text)}

    def read(self, message_id, offset=0):
        if offset < 0:
            raise MailError("Choose a nonnegative offset.")
        item = self._item(message_id)
        text = _body(item)
        if text is None:
            raise MailError(
                "Outlook did not expose the body. Check protection or policy in Outlook."
            )
        end = offset + CHUNK
        return {
            **_header(item, item.Parent),
            "body": text[offset:end],
            "next_offset": end if end < len(text) else None,
        }

    def list_attachments(self, message_id):
        files = self._item(message_id).Attachments
        result = []
        for index in range(1, files.Count + 1):
            try:
                result.append(_attachment_info(files.Item(index), index))
            except Exception:  # noqa: BLE001 - report unavailable files individually
                result.append(
                    {
                        "index": index,
                        "supported": False,
                        "reason": "Outlook did not expose the attachment metadata.",
                    }
                )
        return {"message_id": message_id, "attachments": result}

    def attachment(self, message_id, index):
        files = self._item(message_id).Attachments
        if not 1 <= index <= files.Count:
            raise MailError("Choose a one-based index from list_attachments.")
        try:
            file = files.Item(index)
            info = _attachment_info(file, index)
            if not info["supported"]:
                raise MailError(info["reason"])
            # Only an allowlisted extension is carried into the generated temporary path.
            suffix = attachments.suffix_for(info["filename"])
            with tempfile.TemporaryDirectory(prefix="email-agent-") as directory:
                path = Path(directory) / f"payload{suffix}"
                file.SaveAsFile(str(path))
                with path.open("rb") as stream:
                    data = stream.read(attachments.MAX_BYTES + 1)
        except MailError:
            raise
        except Exception:  # noqa: BLE001 - do not expose COM errors or local paths
            raise MailError(
                "Outlook could not export the attachment. Check protection and local permissions."
            ) from None
        if not 0 < len(data) <= attachments.MAX_BYTES:
            raise MailError("Attachment is empty or exceeds the 15 MiB limit.")
        return info, data

    def _compose(self, mail: Outgoing):
        self.config.require_send()
        item = self.app.CreateItem(OL_MAIL_ITEM)
        _bind_sender(item, self.account)
        item.BodyFormat = OL_FORMAT_PLAIN
        item.Subject = mail.subject
        item.Body = mail.body
        recipients = item.Recipients
        for address in mail.to:
            recipients.Add(address).Type = OL_TO
        if not recipients.ResolveAll():
            raise MailError("Outlook could not resolve every recipient. Nothing sent.")
        actual = Counter((r.Type, _recipient_address(r).casefold()) for r in _entries(recipients))
        if actual != Counter((OL_TO, a.casefold()) for a in mail.to):
            raise MailError("Outlook changed the recipients. Nothing sent.")
        sender = item.SendUsingAccount
        if (
            sender is None
            or sender.SmtpAddress.casefold() != self.config.account.casefold()
            or sender.DeliveryStore.StoreID != self.store.StoreID
        ):
            raise MailError("Outlook did not select the approved sending account. Nothing sent.")
        return item

    def open_compose(self, mail: Outgoing):
        self._compose(mail).Display(False)
        return {"status": "opened_in_outlook", "sent": False}

    def send(self, mail: Outgoing):
        item = self._compose(mail)
        try:
            item.Send()
        except Exception:  # noqa: BLE001 - once invoked, the outcome may be uncertain
            raise MailError(
                "Send unconfirmed. Check Outbox and Sent Items before retrying."
            ) from None
        return {"status": "submitted_to_outlook", "delivery_confirmed": False}
