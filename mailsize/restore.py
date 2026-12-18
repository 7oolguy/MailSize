"""Put backed-up emails back into the mailbox: each .msg goes into the folder it came from.

Input is a backup made by backup.py: <dest>/<Mailbox>/MailSize-index.jsonl lists every email with
its mailbox, original folder path and .msg file. Only emails the catalog marks as deleted are
offered: the others are still in the mailbox, and restoring them would duplicate them.

Each email becomes a new message in the original folder (recreated by name when it is gone, the
whole path down from the top of the mailbox), filled with IMessage.CopyTo from the .msg file: the
reverse of the backup. The copy carries dates, sender, recipients, flags and attachments, so it
shows up as the received or sent email it was, not as a draft. Exchange gives it a new entry ID,
and the catalog records it as restored so a second run never puts it back twice.
"""
from __future__ import annotations

import csv
import os
import threading
import time
from dataclasses import dataclass, field
from typing import Callable

from mailsize import index
from mailsize.backup import _open_msg_file
from mailsize.scanner import mapi_session, open_store

WORKERS = 8                       # like the backup: uploading is mostly waiting on the server
MAX_CONSECUTIVE_ERRORS = 25
FOLDER_GENERIC, OPEN_IF_EXISTS = 1, 0x1

# Properties the .msg must not hand to the new item: identity and sync keys belong to the old,
# deleted item (reusing them can make Exchange treat the copy as a conflicting version of it),
# and the rest are computed by the store.
EXCLUDE = (
    0x0FFF0102,  # PR_ENTRYID
    0x0FFB0102,  # PR_STORE_ENTRYID
    0x0E090102,  # PR_PARENT_ENTRYID
    0x0FF90102,  # PR_RECORD_KEY
    0x0FF60102,  # PR_INSTANCE_KEY
    0x65E00102,  # PR_SOURCE_KEY
    0x65E10102,  # PR_PARENT_SOURCE_KEY
    0x65E20102,  # PR_CHANGE_KEY
    0x65E30102,  # PR_PREDECESSOR_CHANGE_LIST
    0x340D0003,  # PR_STORE_SUPPORT_MASK (set on the .msg by the backup)
    0x0E080003,  # PR_MESSAGE_SIZE
)

# Label for the folder that "restore into a separate folder" creates at the top of the mailbox.
SEPARATE_FOLDER = "Restaurados pelo MailSize"


@dataclass
class Stats:
    phase: str = "Iniciando"
    folder: str = ""
    done: int = 0
    total: int = 0
    bytes_done: int = 0
    bytes_total: int = 0
    restored: int = 0
    errors: int = 0
    last_error: str = ""
    log_path: str = ""
    stopped: str = ""
    started: float = field(default_factory=time.monotonic)

    @property
    def elapsed(self) -> float:
        return time.monotonic() - self.started

    @property
    def eta(self) -> float | None:
        if self.elapsed < 3 or self.bytes_done <= 0:
            return None
        return (self.bytes_total - self.bytes_done) / (self.bytes_done / self.elapsed)


# ------------------------------------------------------------------ catalog

def find_roots(path: str) -> list[str]:
    """Mailbox folders of a backup: `path` itself if it holds an index, else its subfolders that do."""
    if os.path.exists(os.path.join(path, index.DATA_NAME)):
        return [path]
    try:
        subs = sorted(os.path.join(path, d) for d in os.listdir(path))
    except OSError:
        return []
    return [d for d in subs if os.path.exists(os.path.join(d, index.DATA_NAME))]


def pending(root: str) -> list[dict]:
    """Emails of this backup that were deleted from the mailbox and not restored yet."""
    return [r for r in index.load(root).values()
            if r.get("deleted") and not r.get("restored") and r.get("file") and r.get("mailbox")]


def summary(roots: list[str]) -> dict[tuple[str, str, str], tuple[int, int]]:
    """(root, mailbox, folder) -> (emails, bytes) that can be restored."""
    out: dict[tuple[str, str, str], tuple[int, int]] = {}
    for root in roots:
        for r in pending(root):
            k = (root, r["mailbox"], r.get("folder", ""))
            n, b = out.get(k, (0, 0))
            out[k] = (n + 1, b + int(r.get("size") or 0))
    return out


# ------------------------------------------------------------------ mailbox

def _store_ids(session) -> dict[str, bytes]:
    """Store display name -> entry ID, for every store in the profile."""
    from win32com.mapi import mapi
    from win32com.mapi import mapitags as T

    rows = mapi.HrQueryAllRows(session.GetMsgStoresTable(0), (T.PR_ENTRYID, T.PR_DISPLAY_NAME_W), None, None, 0)
    return {name: seid for (_, seid), (_, name) in rows}


def _ensure_folder(store, names: list[str]) -> bytes:
    """Entry ID of the folder at `names` below the top of the mailbox, creating what's missing.

    OPEN_IF_EXISTS opens a folder that already has the name, so restoring into Caixa de Entrada
    or into a folder that's still there reuses it instead of making a duplicate.
    """
    from win32com.mapi import mapi
    from win32com.mapi import mapitags as T

    (_, eid), = store.GetProps((T.PR_IPM_SUBTREE_ENTRYID,), 0)[1]
    for name in names:
        parent = store.OpenEntry(eid, None, mapi.MAPI_MODIFY | mapi.MAPI_DEFERRED_ERRORS)
        child = parent.CreateFolder(FOLDER_GENERIC, name, None, None, OPEN_IF_EXISTS | mapi.MAPI_UNICODE)
        (_, eid), = child.GetProps((T.PR_ENTRYID,), 0)[1]
    return eid


def restore_one(folder, path: str):
    """Create a message in `folder` with everything from the .msg at `path`. Raises on failure."""
    from win32com.mapi import mapi

    stg, src = _open_msg_file(path)
    dst = folder.CreateMessage(None, 0)
    # Flags (read, not a draft) can only be set before the first save, so CopyTo goes first.
    src.CopyTo([], EXCLUDE, 0, None, mapi.IID_IMessage, dst, 0)
    dst.SaveChanges(0)


_local = threading.local()


def _worker_init():
    import pythoncom

    pythoncom.CoInitialize()
    _local.session = mapi_session()
    _local.folders = {}


def _one(seid: bytes, feid: bytes, path: str):
    """Pool task: each worker opens the target folder once in its own MAPI session."""
    from win32com.mapi import mapi

    if (seid, feid) not in _local.folders:
        store = open_store(_local.session, seid)[0]
        _local.folders[(seid, feid)] = (store, store.OpenEntry(feid, None, mapi.MAPI_MODIFY | mapi.MAPI_DEFERRED_ERRORS))
    restore_one(_local.folders[(seid, feid)][1], path)


# ---------------------------------------------------------------------- run

def run(selection: dict[str, set[str]], progress: Callable[[Stats], None], cancel: threading.Event,
        workers: int = WORKERS, separate: bool = False, limit: int = 0) -> Stats:
    """Restore the pending emails of the chosen folders: {mailbox root: {folder path, …}}.

    separate=True puts everything under SEPARATE_FOLDER (same subfolders below it) instead of the
    original folders, for people who want to look first. limit caps emails per run (tests).
    Call from a worker thread.
    """
    import pythoncom
    from concurrent.futures import ThreadPoolExecutor

    todo = [(root, r) for root, folders in selection.items() for r in pending(root) if r.get("folder", "") in folders]
    todo.sort(key=lambda x: (x[0], x[1]["mailbox"], x[1].get("folder", ""), x[1].get("date", "")))
    if limit:
        todo = todo[:limit]
    st = Stats(total=len(todo), bytes_total=sum(int(r.get("size") or 0) for _, r in todo))
    if not todo:
        st.phase = "Nada para restaurar"
        progress(st)
        return st
    dest = os.path.dirname(next(iter(selection)))
    st.log_path = os.path.join(dest, time.strftime("MailSize-restauracao-%Y%m%d-%H%M%S.csv"))
    pythoncom.CoInitialize()
    workers = max(1, min(int(workers), 16))
    pool = ThreadPoolExecutor(workers, initializer=_worker_init)
    writers: dict[str, index.Writer] = {}
    try:
        session = mapi_session()
        stores = _store_ids(session)
        opened: dict[bytes, object] = {}
        consecutive = 0
        with open(st.log_path, "w", newline="", encoding="utf-8-sig") as f:
            log = csv.writer(f)
            log.writerow(["situação", "caixa", "pasta", "arquivo", "assunto", "tamanho", "erro"])
            # One folder at a time: create it, upload its emails, record them, then the next.
            groups: dict[tuple[str, str, str], list[dict]] = {}
            for root, r in todo:
                groups.setdefault((root, r["mailbox"], r.get("folder", "")), []).append(r)
            for (root, mailbox, folder_path), recs in groups.items():
                if st.stopped or cancel.is_set():
                    st.stopped = st.stopped or "cancelado pelo usuário"
                    break
                st.phase, st.folder = "Restaurando", f"{mailbox}/{folder_path}"
                progress(st)
                try:
                    if mailbox not in stores:
                        raise RuntimeError(f"a caixa {mailbox} não está neste perfil do Outlook")
                    seid = stores[mailbox]
                    if seid not in opened:
                        opened[seid] = open_store(session, seid)[0]
                    names = [n for n in folder_path.split("/") if n]
                    feid = _ensure_folder(opened[seid], [SEPARATE_FOLDER, *names] if separate else names)
                except Exception as e:
                    st.errors += len(recs)
                    st.last_error = f"{mailbox}/{folder_path}: {e}"
                    for r in recs:
                        log.writerow(["erro", mailbox, folder_path, r["file"], r.get("subject", ""), r.get("size", ""), str(e)])
                        st.done += 1
                        st.bytes_done += int(r.get("size") or 0)
                    progress(st)
                    continue

                if root not in writers:
                    writers[root] = index.Writer(root)
                window = workers * 8
                for i in range(0, len(recs), window):
                    if cancel.is_set():
                        st.stopped = "cancelado pelo usuário"
                    if st.stopped:
                        break
                    batch = [(r, pool.submit(_one, seid, feid, os.path.join(root, r["file"]))) for r in recs[i:i + window]]
                    for r, fut in batch:
                        try:
                            fut.result()
                            st.restored += 1
                            consecutive = 0
                            # Last record wins: the email is in the mailbox again, and won't be offered twice.
                            writers[root].add(r | {"deleted": False, "restored": time.strftime("%Y-%m-%dT%H:%M")})
                            log.writerow(["restaurado", mailbox, folder_path, r["file"], r.get("subject", ""), r.get("size", ""), ""])
                        except Exception as e:
                            st.errors += 1
                            consecutive += 1
                            st.last_error = f"{r['file']}: {e}"
                            log.writerow(["erro", mailbox, folder_path, r["file"], r.get("subject", ""), r.get("size", ""), str(e)])
                            if consecutive >= MAX_CONSECUTIVE_ERRORS:
                                st.stopped = f"{consecutive} erros seguidos, parado por segurança (veja o último erro)"
                        st.done += 1
                        st.bytes_done += int(r.get("size") or 0)
                        progress(st)
                    writers[root].flush()
                    f.flush()
        for root, w in writers.items():
            w.close()
            st.phase = "Atualizando o índice"
            progress(st)
            index.write_html(root)
        st.phase = "Interrompido" if st.stopped else "Concluído"
        progress(st)
        return st
    finally:
        for w in writers.values():
            if not w.f.closed:
                w.close()
        pool.shutdown(wait=True)
        pythoncom.CoUninitialize()
