"""A tiny pretend Outlook, so tests can run anywhere with no Outlook installed.

It copies only the parts of Outlook's object model that this project uses.
Like the real thing: moving an item gives it a NEW EntryID.
"""
from __future__ import annotations

import itertools
from datetime import datetime, timedelta, timezone

_ids = itertools.count(1)


def _eid(prefix: str) -> str:
    return f"{prefix}-{next(_ids):05d}"


class _CountList(list):
    @property
    def Count(self):
        return len(self)


class FakePropertyAccessor:
    def __init__(self, props):
        self.props = props

    def GetProperty(self, tag):
        if tag in self.props:
            return self.props[tag]
        raise KeyError(tag)


class FakeAttachment:
    def __init__(self, name="file.pdf", size=1000):
        self.FileName, self.Size = name, size


class FakeRecipient:
    def __init__(self, name, address, type_=1):
        self.Name, self.Address, self.Type = name, address, type_
        self.PropertyAccessor = FakePropertyAccessor({})


class FakeMail:
    Class = 43

    def __init__(self, folder, subject="Hello", sender_name="Alice", sender_addr="alice@example.com",
                 received=None, unread=True, categories="", conversation_id="conv-1", message_id=None,
                 attachments=0, props=None):
        self.EntryID = _eid("mail")
        self.Subject, self.SenderName, self.SenderEmailAddress = subject, sender_name, sender_addr
        self.ReceivedTime = received or datetime(2026, 12, 1, 9, 0, tzinfo=timezone.utc)
        self.UnRead, self.Categories, self.ConversationID = unread, categories, conversation_id
        self.To, self.CC, self.Body = "me@example.com", "", "Body text " * 10
        self.Importance, self.Size = 1, 2048
        self.Attachments = _CountList(FakeAttachment() for _ in range(attachments))
        self.Recipients = [FakeRecipient("Me", "me@example.com")]
        p = {"http://schemas.microsoft.com/mapi/proptag/0x1035001E": message_id or f"<{self.EntryID}@mail>"}
        p.update(props or {})
        self.PropertyAccessor = FakePropertyAccessor(p)
        self.Parent = folder
        self.saved = 0
        folder._items.append(self)

    # Attachments.Count is used by the code; make list-with-Count behave
    @property
    def _att(self):
        return self.Attachments

    def Save(self):
        self.saved += 1

    def Move(self, target):
        self.Parent._items.remove(self)
        self.Parent = target
        target._items.append(self)
        self.EntryID = _eid("mail")  # real Outlook changes the id on move
        return self

    def Copy(self):
        dup = FakeMail(self.Parent, self.Subject, self.SenderName, self.SenderEmailAddress, self.ReceivedTime,
                       self.UnRead, self.Categories, self.ConversationID,
                       message_id=self.PropertyAccessor.GetProperty("http://schemas.microsoft.com/mapi/proptag/0x1035001E"))
        return dup


class FakeItems:
    def __init__(self, items):
        self._list = list(items)
        self._pos = 0
        self.last_filter = None

    def Sort(self, *_):
        self._list.sort(key=lambda m: getattr(m, "ReceivedTime", datetime.min.replace(tzinfo=timezone.utc)), reverse=True)

    def Restrict(self, text):
        """Only understands sender / subject text searches (LIKE '%x%'); date and read filters are ignored."""
        import re
        self.last_filter = text
        subj = re.findall(r'httpmail:subject" LIKE \'%(.*?)%\'', text)
        send = re.findall(r'httpmail:fromname" LIKE \'%(.*?)%\'', text)
        keep = self._list
        for t in subj:
            keep = [m for m in keep if t.lower() in (m.Subject or "").lower()]
        for t in send:
            keep = [m for m in keep if t.lower() in f"{m.SenderName} {m.SenderEmailAddress}".lower()]
        out = FakeItems(keep)
        out.last_filter = text
        return out

    def GetFirst(self):
        self._pos = 0
        return self.GetNext()

    def GetNext(self):
        if self._pos < len(self._list):
            self._pos += 1
            return self._list[self._pos - 1]
        return None

    @property
    def Count(self):
        return len(self._list)


class FakeFolder:
    def __init__(self, name, parent, store):
        self.Name, self.Parent, self.Store = name, parent, store
        self.EntryID = _eid("folder")
        self._folders: list[FakeFolder] = []
        self._items: list = []
        self.last_items = None
        if isinstance(parent, FakeFolder):
            parent._folders.append(self)

    @property
    def Folders(self):
        return _CountList(self._folders)

    @property
    def Items(self):
        self.last_items = FakeItems(self._items)
        return self.last_items

    @property
    def FolderPath(self):
        if isinstance(self.Parent, FakeFolder):
            return f"{self.Parent.FolderPath}\\{self.Name}"
        return f"\\\\{self.Store.DisplayName}"

    @property
    def UnReadItemCount(self):
        return sum(1 for i in self._items if getattr(i, "UnRead", False))

    def sub(self, name):
        return FakeFolder(name, self, self.Store)


class FakeStore:
    def __init__(self, name):
        self.DisplayName = name
        self.StoreID = _eid("store")
        self.root = FakeFolder(name, self, self)  # a root's Parent is the store itself (as in Outlook)
        self.root.Parent = self
        self.inbox = self.root.sub("Inbox")
        self.sent = self.root.sub("Sent Items")
        self.drafts = self.root.sub("Drafts")
        self.deleted = self.root.sub("Deleted Items")
        self.junk = self.root.sub("Junk Email")
        self.outbox = self.root.sub("Outbox")
        self._defaults = {6: self.inbox, 5: self.sent, 16: self.drafts, 3: self.deleted, 23: self.junk, 4: self.outbox}

    def GetRootFolder(self):
        return self.root

    def GetDefaultFolder(self, n):
        return self._defaults[n]


class FakeAccount:
    def __init__(self, smtp, store):
        self.SmtpAddress, self.DeliveryStore = smtp, store


class FakeNamespace:
    def __init__(self, stores, accounts=()):
        self._stores = list(stores)
        self.Stores = _CountList(self._stores)
        self.Accounts = list(accounts)
        self.DefaultStore = self._stores[0]

    def GetItemFromID(self, entry_id):
        def walk(folder):
            for it in folder._items:
                if it.EntryID == entry_id:
                    return it
            for f in folder._folders:
                found = walk(f)
                if found:
                    return found
            return None
        for s in self._stores:
            found = walk(s.root)
            if found:
                return found
        raise RuntimeError("item not found")


def make_world():
    """Two mailboxes. Returns (namespace, personal, shared)."""
    personal = FakeStore("Me (personal)")
    shared = FakeStore("Team Inbox")
    personal.root.sub("_ToDelete")
    clients = personal.inbox.sub("Clients")
    clients.sub("Acme")
    personal.root.sub("Receipts")
    ns = FakeNamespace([personal, shared], [FakeAccount("me@example.com", personal), FakeAccount("team@example.com", shared)])
    return ns, personal, shared


def days_ago(n):
    return datetime(2026, 12, 10, 9, 0, tzinfo=timezone.utc) - timedelta(days=n)
