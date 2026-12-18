"""Restore picks only emails that left the mailbox and haven't come back (no Outlook needed)."""
import json
import os
import sys
import tempfile
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from mailsize import index, restore


def test_pending_and_roots():
    with tempfile.TemporaryDirectory() as dest:
        root = os.path.join(dest, "pat@contoso.com")
        os.makedirs(root)
        base = {"mailbox": "pat@contoso.com", "folder": "TODO", "file": "2024/x.msg", "size": 10}
        recs = [base | {"id": "a", "deleted": True},                               # pending
                base | {"id": "b", "deleted": False},                              # still in the mailbox
                base | {"id": "c", "deleted": True},
                base | {"id": "c", "deleted": False, "restored": "2026-12-18T10:00"},  # last record wins
                base | {"id": "d", "deleted": True, "folder": "Caixa de Entrada/Sub", "size": 5}]
        with open(os.path.join(root, index.DATA_NAME), "w", encoding="utf-8") as f:
            f.writelines(json.dumps(r) + "\n" for r in recs)
        # The mailbox folder or the folder above it both find the backup.
        assert restore.find_roots(root) == [root] and restore.find_roots(dest) == [root]
        assert sorted(r["id"] for r in restore.pending(root)) == ["a", "d"]
        assert restore.summary([root]) == {(root, "pat@contoso.com", "TODO"): (1, 10),
                                           (root, "pat@contoso.com", "Caixa de Entrada/Sub"): (1, 5)}


if __name__ == "__main__":
    test_pending_and_roots(); print("restore ok")
