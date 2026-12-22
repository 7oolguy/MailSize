"""A dropped Exchange connection pauses and reconnects instead of failing emails (no Outlook needed).

MAPI is faked: backup_one and DeleteMessages raise MAPI_E_NETWORK_ERROR while the "server" is down.
"""
import os
import sys
import tempfile
import threading
import types
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from mailsize import backup

NET = (-2147221227, "OLE error 0x80040115", None, None)   # MAPI_E_NETWORK_ERROR as pywin32 raises it


class ComError(Exception):
    pass


def fake_mapi(server):
    """Stand-in pythoncom / win32com.mapi; server["down"] / ["del_down"] = how many more copies / deletes fail."""
    def call(key="down"):
        if server[key] > 0:
            server[key] -= 1
            raise ComError(*NET)

    class Folder:
        def DeleteMessages(self, ids, *_):
            call("del_down")
            server["deleted"] += len(ids)

    store = types.SimpleNamespace(OpenEntry=lambda *a: Folder())
    mapi = types.SimpleNamespace(MAPI_MODIFY=1, MAPI_DEFERRED_ERRORS=8)
    mods = {"pythoncom": types.SimpleNamespace(CoInitialize=lambda: None, CoUninitialize=lambda: None),
            "win32com": types.ModuleType("win32com"), "win32com.mapi": types.SimpleNamespace(mapi=mapi)}

    def backup_one(_store, eid, size, *a):
        call()
        n = eid.decode()
        return {"id": n, "date": "", "year": 2024, "mailbox": "pat@contoso.com", "folder": "Caixa de Entrada",
                "category": "outros", "tags": [], "from_name": "", "from": "", "to": "", "cc": "", "subject": n,
                "attachments": [], "size": size, "file": f"2024/{n}.msg", "deleted": False, "view": "",
                "preview": "", "text": "", "backed_up": "", "_t": {}}

    patches = {"mapi_session": lambda: object(), "open_store": lambda s, seid: (store, "servidor"),
               "backup_one": backup_one, "RETRY_DELAYS": (0, 0, 0)}
    return mods, patches


def run(server):
    mods, patches = fake_mapi(server)
    saved_mods = {k: sys.modules.get(k) for k in mods}
    saved = {k: getattr(backup, k) for k in patches}
    sys.modules.update(mods)
    for k, v in patches.items():
        setattr(backup, k, v)
    try:
        with tempfile.TemporaryDirectory() as dest:
            job = [(2024, (b"s", b"f", "pat@contoso.com/Caixa de Entrada"), [(b"m%d" % i, 10) for i in range(5)],
                    backup.BACKUP)]
            return backup.run(job, dest, True, lambda st: None, threading.Event(), set(), workers=2)
    finally:
        for k, v in saved_mods.items():
            if v is None:
                sys.modules.pop(k, None)
            else:
                sys.modules[k] = v
        for k, v in saved.items():
            setattr(backup, k, v)


def test_classifies_network_errors():
    assert backup.is_network_error(ComError(*NET))
    assert backup.is_network_error(ComError(-2147352567, "Exception", (0, None, None, None, 0, -2147221227), None))
    assert not backup.is_network_error(ComError(-2147467259, "Erro não especificado", None, None))   # E_FAIL
    assert not backup.is_network_error(ValueError("verificação falhou"))


def test_blip_is_waited_out():
    # Two copy rounds fail, then one delete call: all retried, nothing counted as an error.
    server = {"down": 5 + 1, "del_down": 1, "deleted": 0}
    gen = backup._generation[0]
    st = run(server)
    assert (st.saved, st.errors, st.stopped) == (5, 0, ""), (st.saved, st.errors, st.stopped)
    assert server["deleted"] == st.deleted == 5
    assert backup._generation[0] > gen   # workers were told to log on again


def test_gives_up_when_server_stays_down():
    st = run({"down": 10 ** 6, "del_down": 0, "deleted": 0})
    assert st.stopped == backup.OFFLINE_STOP
    assert (st.saved, st.deleted, st.errors) == (0, 0, 5)


if __name__ == "__main__":
    test_classifies_network_errors(); test_blip_is_waited_out(); test_gives_up_when_server_stays_down()
    print("reconnect ok")
