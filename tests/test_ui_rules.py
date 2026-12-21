"""Main window rules that protect the backup: where it goes, and what a plain click can do."""
import os
import sys
import types
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
import mailsize.__main__ as M


def test_cloud_destination():
    # OneDrive for Business is the default and counts as "in the cloud"; a local disk doesn't.
    import tempfile
    tmp = tempfile.mkdtemp()
    od = os.path.join(tmp, "OneDrive - IATec")
    old = os.environ.get("OneDriveCommercial")
    os.environ["OneDriveCommercial"] = od
    M.cloud_roots.cache_clear()
    assert M.default_dest() == os.path.join(od, M.BACKUP_FOLDER)
    assert M.in_cloud(M.default_dest()) and M.in_cloud(od)
    assert not M.in_cloud(od + " Old")   # prefix of the name, not the folder
    assert not M.in_cloud(os.path.join(tmp, "pendrive")) and not M.in_cloud("")
    if old is None:
        del os.environ["OneDriveCommercial"]
    else:
        os.environ["OneDriveCommercial"] = old
    M.cloud_roots.cache_clear()


def test_click_never_purges():
    # A plain click toggles ☐/☑ only; "delete without backup" is reachable only from the right-click menu.
    fake = types.SimpleNamespace(actions={(2021, (b"s", b"f", "mbx/Inbox")): M.PURGE}, running=False,
                                 res=object(), rows={"r": (2021, (b"s", b"f", "mbx/Inbox"))})
    fake.tree = types.SimpleNamespace(identify_row=lambda y: "r", identify_element=lambda x, y: "text")
    fake.members = lambda node: M.App.members(fake, node)
    fake.set_node = lambda node, a: fake.actions.update({k: a for k in fake.members(node)})
    fake.refresh_buttons = lambda: None
    ev = types.SimpleNamespace(x=0, y=0)
    seen = []
    for _ in range(4):
        M.App.on_click(fake, ev)
        seen.append(next(iter(fake.actions.values())))
    assert seen == [M.BACKUP, M.SKIP, M.BACKUP, M.SKIP]


if __name__ == "__main__":
    test_cloud_destination(); test_click_never_purges(); print("ui rules ok")
