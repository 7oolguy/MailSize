"""An email counts as deleted only when the server no longer shows it (no Outlook needed).

Real case: DeleteMessages returned without error, the log said "apagado", and a new scan
still found every email in its original folder.
"""
import os
import sys
sys.path.insert(0, os.path.dirname(__file__))
from fake_mapi import Server, backup, run


def test_retries_with_table_ids():
    # The server ignores the scan's long-term IDs: the retry with the table's IDs must delete them.
    for action in (backup.BACKUP, backup.PURGE):
        server = Server(lt_deletes=False)
        st, rows = run(server, action)
        assert not server.items, action
        assert st.errors == 0 and (st.deleted if action == backup.BACKUP else st.purged) == 5, action
        assert [r["apagado"] for r in rows] == ["sim"] * 5, action


def test_refused_delete_is_reported():
    # The server deletes nothing and raises nothing: the log must say so, per email.
    for action in (backup.BACKUP, backup.PURGE):
        server = Server(can_delete=False)
        st, rows = run(server, action)
        assert len(server.items) == 5, action
        assert (st.deleted, st.purged, st.errors) == (0, 0, 5), action
        assert [r["apagado"] for r in rows] == ["não"] * 5, action
        assert all(r["erro"] == backup.NOT_DELETED for r in rows), action
        if action == backup.BACKUP:   # the backups themselves are fine
            assert st.saved == 5 and all(r["situação"] == "salvo" for r in rows)


if __name__ == "__main__":
    test_retries_with_table_ids(); test_refused_delete_is_reported()
    print("delete ok")
