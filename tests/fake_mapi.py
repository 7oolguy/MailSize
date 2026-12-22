"""A tiny fake Exchange for backup.run tests (no Outlook): not a test file itself, imported by test_*.py.

One folder of emails, each with a long-term ID (what the scan uses) and a short table ID.
Knobs reproduce what real mailboxes did: dropped connections, DeleteMessages that ignores
long-term IDs or ignores everything, both "succeeding" the way MAPI warnings do.
"""
import csv
import glob
import os
import sys
import tempfile
import threading
import types
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from mailsize import backup

NET = (-2147221227, "OLE error 0x80040115", None, None)   # MAPI_E_NETWORK_ERROR as pywin32 raises it
PR_ENTRYID = 0x0FFF0102


class ComError(Exception):
    pass


class Server:
    def __init__(self, n=5, down=0, del_down=0, lt_deletes=True, can_delete=True):
        self.items = {b"m%d" % i: b"s%d" % i for i in range(n)}   # long-term ID -> table ID
        self.n, self.down, self.del_down = n, down, del_down
        self.lt_deletes, self.can_delete = lt_deletes, can_delete

    def fail(self, key):
        if getattr(self, key) > 0:
            setattr(self, key, getattr(self, key) - 1)
            raise ComError(*NET)

    # --- folder
    def DeleteMessages(self, ids, *_):
        self.fail("del_down")
        if not self.can_delete:
            return                       # MAPI_W_PARTIAL_COMPLETION: a warning, so no exception
        short = {v: k for k, v in self.items.items()}
        for i in ids:
            if i in short:
                del self.items[short[i]]
            elif i in self.items and self.lt_deletes:
                del self.items[i]

    def GetContentsTable(self, _):
        rows = [[(PR_ENTRYID, s), (backup.PR_LONGTERM_ENTRYID_FROM_TABLE, lt)] for lt, s in self.items.items()]
        return types.SimpleNamespace(SetColumns=lambda *a: None,
                                     QueryRows=lambda n, _f: [rows.pop(0) for _ in range(min(n, len(rows)))])


def _record(eid, size):
    n = eid.decode()
    return {"id": n, "date": "", "year": 2024, "mailbox": "pat@contoso.com", "folder": "Caixa de Entrada",
            "category": "outros", "tags": [], "from_name": "", "from": "", "to": "", "cc": "", "subject": n,
            "attachments": [], "size": size, "file": f"2024/{n}.msg", "deleted": False, "view": "",
            "preview": "", "text": "", "backed_up": "", "_t": {}}


def run(server: Server, action=backup.BACKUP):
    """backup.run with delete_after over the server's emails: (Stats, log rows as dicts)."""
    mapi = types.SimpleNamespace(MAPI_MODIFY=1, MAPI_DEFERRED_ERRORS=8)
    tags = types.SimpleNamespace(PR_ENTRYID=PR_ENTRYID, PROP_TYPE=lambda t: t & 0xFFFF, PT_ERROR=0x000A)
    mods = {"pythoncom": types.SimpleNamespace(CoInitialize=lambda: None, CoUninitialize=lambda: None),
            "win32com": types.ModuleType("win32com"),
            "win32com.mapi": types.SimpleNamespace(mapi=mapi, mapitags=tags),
            "win32com.mapi.mapitags": tags}
    store = types.SimpleNamespace(OpenEntry=lambda *a: server)

    def backup_one(_store, eid, size, *a):
        server.fail("down")
        return _record(eid, size)

    patches = {"mapi_session": lambda: object(), "open_store": lambda s, seid: (store, "servidor"),
               "backup_one": backup_one, "RETRY_DELAYS": (0, 0, 0)}
    saved_mods = {k: sys.modules.get(k) for k in mods}
    saved = {k: getattr(backup, k) for k in patches}
    sys.modules.update(mods)
    for k, v in patches.items():
        setattr(backup, k, v)
    try:
        with tempfile.TemporaryDirectory() as dest:
            job = [(2024, (b"s", b"f", "pat@contoso.com/Caixa de Entrada"),
                    [(eid, 10) for eid in list(server.items)], action)]
            st = backup.run(job, dest, True, lambda st: None, threading.Event(), set(), workers=2)
            with open(glob.glob(os.path.join(dest, "MailSize-*.csv"))[0], encoding="utf-8-sig") as f:
                return st, list(csv.DictReader(f))
    finally:
        for k, v in saved_mods.items():
            if v is None:
                sys.modules.pop(k, None)
            else:
                sys.modules[k] = v
        for k, v in saved.items():
            setattr(backup, k, v)
