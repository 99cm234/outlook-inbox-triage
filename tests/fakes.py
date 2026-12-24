"""A tiny pretend Outlook, so tests can run anywhere with no Outlook installed.

It copies only the parts of Outlook's object model that this project uses.
Like the real thing: moving an item gives it a NEW EntryID.
"""
from __future__ import annotations

import itertools
from datetime import datetime, timedelta, timezone

_ids = itertools.count(1)

# Spy: every call the project promises never to make lands here. Tests assert it stays empty.
FORBIDDEN_CALLS: list[str] = []
ADDED_FOLDERS: list = []     # folders made through Folders.Add, so tests can prove a refusal made none
MOVED_FOLDERS: list = []     # folders moved through MoveTo

_PR_SMTP = "http://schemas.microsoft.com/mapi/proptag/0x39FE001E"


def _eid(prefix: str) -> str:
    return f"{prefix}-{next(_ids):05d}"


class _CountList(list):
    @property
    def Count(self):
        return len(self)


class _FolderList(_CountList):
    """`folder.Folders`: a list of subfolders that also has Outlook's Add (this is the only way tests make folders)."""

    def __init__(self, owner, hide=()):
        super().__init__(f for f in owner._folders if f not in hide)
        self._owner = owner

    def Add(self, name, kind=None):
        if any(f.Name.lower() == name.lower() for f in self._owner._folders):
            raise RuntimeError("a folder with that name already exists")
        f = FakeFolder(name, self._owner, self._owner.Store)
        f.DefaultItemType = 0 if kind == 6 else 99
        ADDED_FOLDERS.append(f)
        return f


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
    """Addresses ending @unresolvable.test never resolve (like an address Outlook cannot find)."""

    def __init__(self, name, address, type_=1, smtp=None):
        self.Name, self.Address, self.Type = name, address, type_
        self.Resolved = not str(address).endswith("@unresolvable.test")
        self.PropertyAccessor = FakePropertyAccessor({_PR_SMTP: smtp} if smtp else {})

    def Delete(self):
        FORBIDDEN_CALLS.append("Recipient.Delete")


class FakeRecipients(_CountList):
    def ResolveAll(self):
        return all(r.Resolved for r in self)

    def Remove(self, *_):
        FORBIDDEN_CALLS.append("Recipients.Remove")


class FakeMail:
    Class = 43

    def __init__(self, folder, subject="Hello", sender_name="Alice", sender_addr="alice@example.com",
                 received=None, unread=True, categories="", conversation_id="conv-1", message_id=None,
                 attachments=0, props=None, unsaved=False, sent=True, body_format=1, html=None):
        self.EntryID = _eid("mail")
        self.Subject, self.SenderName, self.SenderEmailAddress = subject, sender_name, sender_addr
        self.ReceivedTime = received or datetime(2026, 12, 1, 9, 0, tzinfo=timezone.utc)
        self.UnRead, self.Categories, self.ConversationID = unread, categories, conversation_id
        self._to, self._cc, self._body = "me@example.com", "", "Body text " * 10
        self._html = html if html is not None else "<html><body><p>Body text</p></body></html>"
        self.BodyFormat, self.Sent = body_format, sent
        self.SendUsingAccount, self.SentOnBehalfOfName = None, ""
        self.aliases: dict[str, str] = {}         # typed address -> the address Outlook resolves it to
        self.reply_all_extra: list[str] = []      # extra Cc addresses a reply-all will add (for limit tests)
        self.Importance, self.Size = 1, 2048
        self.Attachments = _CountList(FakeAttachment() for _ in range(attachments))
        self.Recipients = FakeRecipients([FakeRecipient("Me", "me@example.com")])
        p = {"http://schemas.microsoft.com/mapi/proptag/0x1035001E": message_id or f"<{self.EntryID}@mail>"}
        p.update(props or {})
        self.PropertyAccessor = FakePropertyAccessor(p)
        self.Parent = folder
        self.saved = 0
        self._persisted = not unsaved
        if self._persisted:
            folder._items.append(self)
        self._snapshot()

    def _snapshot(self):
        self._saved = (self.Subject, self._body, self._html, self._to, self._cc,
                       [(r.Name, r.Address, r.Type) for r in self.Recipients])

    def Close(self, mode):
        """Like Outlook: Close(1) throws away changes made since the last Save()."""
        assert mode == 1, "only discarding is ever allowed"
        self.Subject, self._body, self._html, self._to, self._cc, recips = self._saved
        self.Recipients[:] = [FakeRecipient(n, a, t) for n, a, t in recips]

    # ---- text and recipients, behaving like Outlook's properties
    @property
    def Body(self):
        if self.BodyFormat == 2:
            import re
            return re.sub(r"<[^>]+>", "", self._html)
        return self._body

    @Body.setter
    def Body(self, value):
        self._body = value

    @property
    def HTMLBody(self):
        return self._html

    @HTMLBody.setter
    def HTMLBody(self, value):
        self._html = value

    def _set_recipients(self, kind, text):
        self.Recipients[:] = [r for r in self.Recipients if r.Type != kind]
        for addr in [a.strip() for a in text.split(";") if a.strip()]:
            self.Recipients.append(FakeRecipient(addr, self.aliases.get(addr, addr), kind))

    @property
    def To(self):
        return self._to

    @To.setter
    def To(self, value):
        self._to = value
        self._set_recipients(1, value)

    @property
    def CC(self):
        return self._cc

    @CC.setter
    def CC(self, value):
        self._cc = value
        self._set_recipients(2, value)

    @property
    def BCC(self):
        return "; ".join(r.Address for r in self.Recipients if r.Type == 3)

    def add_bcc(self, address):
        self.Recipients.append(FakeRecipient(address, address, 3))

    # Attachments.Count is used by the code; make list-with-Count behave
    @property
    def _att(self):
        return self.Attachments

    def Save(self):
        self.saved += 1
        self._snapshot()
        if not self._persisted:
            self._persisted = True
            self.Parent._items.append(self)

    def Move(self, target):
        if self._persisted:
            self.Parent._items.remove(self)
        self._persisted = True
        self.Parent = target
        target._items.append(self)
        self.EntryID = _eid("mail")  # real Outlook changes the id on move
        return self

    # ---- Outlook builds replies and forwards as UNSAVED items (they land in Drafts only if saved)
    def _quoted(self, subject_prefix, recipients):
        drafts = self.Parent.Store.drafts
        d = FakeMail(drafts, subject_prefix + self.Subject, unsaved=True, sent=False, body_format=self.BodyFormat,
                     unread=False, conversation_id=self.ConversationID)
        d.Recipients[:] = recipients
        d._to = "; ".join(r.Address for r in recipients if r.Type == 1)
        d._cc = "; ".join(r.Address for r in recipients if r.Type == 2)
        d._body = "\r\n\r\n-----Original Message-----\r\n" + self._body
        d._html = f'<html><body lang=EN-US><div id="divRplyFwdMsg">{self._html}</div></body></html>'
        return d

    def Reply(self):
        return self._quoted("RE: ", [FakeRecipient(self.SenderName, self.SenderEmailAddress, 1)])

    def ReplyAll(self):
        people = [FakeRecipient(self.SenderName, self.SenderEmailAddress, 1)]
        people += [FakeRecipient(r.Name, r.Address, 1) for r in self.Recipients
                   if r.Type == 1 and r.Address != "me@example.com"]
        people += [FakeRecipient(a, a, 2) for a in self.reply_all_extra]
        return self._quoted("RE: ", people)

    def Forward(self):
        d = self._quoted("FW: ", [])
        d.Attachments.extend(self.Attachments)
        return d

    def Send(self):
        FORBIDDEN_CALLS.append("Send")

    def Delete(self):
        FORBIDDEN_CALLS.append("Delete")

    def Display(self, *_):
        FORBIDDEN_CALLS.append("Display")

    def Copy(self):
        dup = FakeMail(self.Parent, self.Subject, self.SenderName, self.SenderEmailAddress, self.ReceivedTime,
                       self.UnRead, self.Categories, self.ConversationID,
                       message_id=self.PropertyAccessor.GetProperty("http://schemas.microsoft.com/mapi/proptag/0x1035001E"))
        return dup


class FakeItems:
    def __init__(self, items, folder=None):
        self._list = list(items)
        self._pos = 0
        self.last_filter = None
        self._folder = folder

    def Add(self, kind="IPM.Note"):
        """Like Outlook: a new item that is NOT stored until Save()."""
        assert kind == "IPM.Note"
        # Verified on a real Outlook: Save() puts a new message in Drafts, not in the folder it was added to.
        return FakeMail(self._folder.Store.drafts, subject="", unsaved=True, sent=False, unread=False,
                        sender_name="", sender_addr="")

    def Remove(self, *_):
        FORBIDDEN_CALLS.append("Items.Remove")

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
        self.DefaultItemType = 0     # 0 = mail folder
        self.fail_move = False
        self.stale_listing = False
        self.last_items = None
        if isinstance(parent, FakeFolder):
            parent._folders.append(self)

    @property
    def Folders(self):
        if self.stale_listing:      # seen live: right after MoveTo the destination's list does not show the arrival yet
            return _FolderList(self, hide=MOVED_FOLDERS)
        return _FolderList(self)

    @property
    def Items(self):
        self.last_items = FakeItems(self._items, self)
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

    def Delete(self):
        FORBIDDEN_CALLS.append("Folder.Delete")

    def MoveTo(self, target):
        """Like Outlook: moves the folder with everything in it, returns nothing. Its EntryID changes (conservative)."""
        if self.fail_move:
            raise RuntimeError("Outlook refused the folder move")
        self.Parent._folders.remove(self)
        target._folders.append(self)
        self.Parent = target
        self.EntryID = _eid("folder")
        MOVED_FOLDERS.append(self)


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
    personal.root.sub("_ToReview")
    clients = personal.inbox.sub("Clients")
    clients.sub("Acme")
    personal.root.sub("Receipts")
    ns = FakeNamespace([personal, shared], [FakeAccount("me@example.com", personal), FakeAccount("team@example.com", shared)])
    return ns, personal, shared


def days_ago(n):
    return datetime(2026, 12, 10, 9, 0, tzinfo=timezone.utc) - timedelta(days=n)
