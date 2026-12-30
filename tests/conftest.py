from datetime import datetime
from types import SimpleNamespace as Obj

import pytest

from email_agent import outlook, profile


class Collection:
    def __init__(self, *values):
        self.rows = list(values)
        self.filters = []

    @property
    def Count(self):
        return len(self.rows)

    def Item(self, index):
        assert index >= 1
        return self.rows[index - 1]

    def Sort(self, field, descending):
        self.rows.sort(key=lambda r: getattr(r, field.strip("[]")), reverse=descending)

    def Restrict(self, expression):
        self.filters.append(expression)
        if expression == "[UnRead] = True":
            return Collection(*(x for x in self.rows if getattr(x, "UnRead", False)))
        assert expression.startswith("@SQL=")
        needle = expression.split("LIKE '%")[1].split("%'")[0].replace("''", "'").lower()
        return Collection(*(x for x in self.rows if needle in x.Subject.lower()))

    def Add(self, address):
        value = Obj(AddressEntry=Obj(Type="SMTP", Address=address))
        self.rows.append(value)
        return value

    def ResolveAll(self):
        return True


@pytest.fixture(autouse=True)
def isolated_home(tmp_path, monkeypatch):
    monkeypatch.setattr(profile, "PATH", tmp_path / ".email-agent" / "profile.json")


@pytest.fixture
def anyio_backend():
    return "asyncio"


@pytest.fixture
def desktop(monkeypatch):
    config = profile.Profile(account="owner@example.com", store_id="DEAD", enable_send=True)
    config.save()

    def folder(name, entry_id, *children):
        return Obj(
            FolderPath=name,
            DefaultItemType=0,
            EntryID=entry_id,
            StoreID=config.store_id,
            Folders=Collection(*children),
            Items=Collection(),
        )

    work = folder("Inbox/Work", "A3")
    inbox = folder("Inbox", "A1", work)
    sent = folder("Sent", "A2")
    root = folder("root", "A0", inbox, sent)
    store = Obj(
        StoreID=config.store_id,
        DisplayName="Local PST",
        GetRootFolder=lambda: root,
        GetDefaultFolder={6: inbox, 5: sent}.get,
    )
    sender = Obj(AccountType=2, SmtpAddress=config.account, DeliveryStore=store)
    other = Obj(AccountType=2, SmtpAddress="other@example.com", DeliveryStore=Obj(StoreID="CAFE"))
    messages = {}

    def add(target, number, subject, unread=True):
        item = Obj(
            EntryID=f"B{number}",
            Class=43,
            Parent=target,
            Subject=subject,
            SenderName="Reader",
            SenderEmailAddress="reader@example.com",
            To=config.account,
            ReceivedTime=datetime(2025, 1, number),
            UnRead=unread,
            Body="private fixture",
        )
        messages[item.EntryID] = item
        target.Items.rows.append(item)
        return item

    add(inbox, 1, "One", False)
    add(inbox, 2, "Two")
    add(work, 3, "O'Brien update")
    inbox.Items.rows.append(Obj(Class=53, Subject="Invite", ReceivedTime=datetime(2025, 1, 4)))

    def retrieve(key, store_id):
        assert store_id == config.store_id
        return messages[key]

    submitted = []
    draft = Obj(Recipients=Collection(), Send=lambda: submitted.append(draft))
    session = Obj(
        Accounts=Collection(other, sender),
        GetItemFromID=retrieve,
        GetFolderFromID=lambda key, sid: work if key == "A3" and sid == config.store_id else None,
    )
    app = Obj(Session=session, CreateItem=lambda kind: draft)
    monkeypatch.setattr(outlook, "on_desktop", lambda operation: operation(app))
    monkeypatch.setattr(
        outlook, "_bind_sender", lambda item, account: setattr(item, "SendUsingAccount", account)
    )
    return Obj(
        config=config,
        box=outlook.Mailbox(app, config),
        app=app,
        store=store,
        inbox=inbox,
        work=work,
        messages=messages,
        draft=draft,
        submitted=submitted,
        sender=sender,
        other=other,
    )
