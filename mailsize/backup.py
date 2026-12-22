"""Back up emails to .msg files, optionally hard-deleting each one only after its file is verified.

Layout:  <dest>/<Mailbox>/<Year>/<Category>/<Folder>/<Sub…>/<YYYY-MM-DD HHMM> - <Subject>.msg
         … plus <same name>.html, the readable view used by the index's reading pane (view.py)
Catalog: <dest>/<Mailbox>/index.html (next to the year folders) + MailSize-index.jsonl, see index.py
Run log: <dest>/MailSize-<timestamp>.csv, one row per email (saved / already / error, deleted yes/no)

The .msg is written straight from the server store (MDB_ONLINE) with
OpenIMsgOnIStg + IMessage.CopyTo, the same way MFCMAPI's "Save as .msg" does.
Outlook COM can't do this: for mail outside the cached-mode sync window,
GetItemFromID fails with "not found".

Emails already in the catalog with their file on disk are not written again,
so "Backup" now and "Backup & delete" later never duplicates files.
"""
from __future__ import annotations

import csv
import os
import shutil
import re
import threading
import time
from dataclasses import dataclass, field
from typing import Callable

from mailsize import index, view
from mailsize.categories import EmailInfo, classify
from mailsize.scanner import CHUNK, PR_LONGTERM_ENTRYID_FROM_TABLE, FolderKey, local_date, mapi_session, open_store

DELETE_HARD_DELETE = 0x10   # DeleteMessages: skip Deleted Items, straight to Recoverable Items
DELETE_CHUNK = 500          # entry IDs per DeleteMessages call
MAX_CONSECUTIVE_ERRORS = 25 # destination gone / disk full: stop instead of failing every email
MAX_PATH = 250              # classic Win32 limit (260) minus headroom for " (n)" and ".part"
# HRESULTs that mean "lost the server", not "this email is bad": MAPI_E_NETWORK_ERROR, MAPI_E_FAILONEPROVIDER,
# MAPI_E_END_OF_SESSION, MAPI_E_TIMEOUT, RPC_E_DISCONNECTED, RPC_S_SERVER_UNAVAILABLE, RPC_S_CALL_FAILED.
# E_FAIL is left out: it also comes from single broken items, and those must count as errors.
NETWORK_ERRORS = {0x80040115, 0x8004011D, 0x80040200, 0x80040401, 0x80010108, 0x800706BA, 0x800706BE}
# Seconds to wait before each new try after the connection drops (~19 min in all, then give up).
# Long runs on big mailboxes hit Exchange's throttling or a network blip; both pass if we wait.
RETRY_DELAYS = (15, 30, 60, 120, 300, 300, 300)
# Log reason when DeleteMessages "succeeds" but the server still has the email (seen on real mailboxes).
NOT_DELETED = "não apagado: continua na caixa depois de apagar (o Exchange recusou; sem permissão para apagar?)"
OFFLINE_STOP = (f"sem conexão com o Exchange por {round(sum(RETRY_DELAYS) / 60)} min; "
                "rode de novo na mesma pasta para continuar de onde parou")
# Emails copied at once, each worker with its own MAPI session. Copying is mostly waiting on the
# server, so a few in flight multiply throughput; more would mostly hit Exchange's per-user limits.
WORKERS = 8                 # default (measured: 4 -> 3.1 MB/s, 8 -> 5.5 MB/s, 16 -> 5.2 MB/s); the window lets people change it (settings.json "workers")

# MAPI tags pywin32's mapitags doesn't define (all _W = Unicode string).
PR_STORE_SUPPORT_MASK, STORE_UNICODE_OK = 0x340D0003, 0x40000
PR_MESSAGE_DELIVERY_TIME, PR_CLIENT_SUBMIT_TIME = 0x0E060040, 0x00390040
PR_MESSAGE_CLASS_W, PR_TRANSPORT_MESSAGE_HEADERS_W = 0x001A001F, 0x007D001F
PR_SENDER_NAME_W, PR_SENDER_ADDRTYPE_W, PR_SENDER_EMAIL_ADDRESS_W = 0x0C1A001F, 0x0C1E001F, 0x0C1F001F
PR_SENDER_SMTP_ADDRESS_W, PR_DISPLAY_TO_W, PR_DISPLAY_CC_W = 0x5D01001F, 0x0E04001F, 0x0E03001F
PR_ADDRTYPE_W, PR_EMAIL_ADDRESS_W, PR_SMTP_ADDRESS_W = 0x3002001F, 0x3003001F, 0x39FE001F
PR_ATTACH_LONG_FILENAME_W, PR_ATTACH_MIME_TAG_W, PR_ATTACH_CONTENT_ID_W = 0x3707001F, 0x370E001F, 0x3712001F
PR_ATTACHMENT_HIDDEN = 0x7FFE000B

# Labels for the CSV log (read by people in Excel); internal values stay stable.
STATUS_LABEL = {"saved": "salvo", "already": "já no backup"}
from mailsize.categories import CATEGORY_LABEL  # noqa: E402  (display names, Portuguese)

# (year, folder, [(entry id, size)]): one unit of work, built from ScanResult.targets.
# Per-folder action chosen in the window. BACKUP: save, then (with delete_after) delete what was verified.
# PURGE: delete without saving (spam, temp folders…); only ever runs with delete_after.
BACKUP, PURGE = "backup", "purge"
Job = list[tuple[int, FolderKey, list[tuple[bytes, int]], str]]   # (year, folder, [(entry id, size)], action)


@dataclass
class Stats:
    phase: str = "Iniciando"
    folder: str = ""
    done: int = 0
    total: int = 0
    bytes_done: int = 0
    bytes_total: int = 0
    saved: int = 0
    already: int = 0          # found in the catalog with its file on disk: not written again
    deleted: int = 0          # backed up, verified, then deleted
    purged: int = 0           # deleted without backup (folders marked "só apagar")
    errors: int = 0
    last_error: str = ""
    log_path: str = ""
    index_path: str = ""
    # Seconds spent per step, summed over all workers (so it can exceed elapsed time). Shows where time goes.
    timing: dict = field(default_factory=lambda: {"server": 0.0, "local": 0.0, "view": 0.0})
    stopped: str = ""         # why it stopped early ("cancelled", "too many errors…"), else ""
    started: float = field(default_factory=time.monotonic)

    @property
    def elapsed(self) -> float:
        return time.monotonic() - self.started

    @property
    def eta(self) -> float | None:
        """Seconds left, from the average byte rate so far (bytes track time better than email count)."""
        if self.elapsed < 3 or self.bytes_done <= 0:
            return None
        return (self.bytes_total - self.bytes_done) / (self.bytes_done / self.elapsed)


# --------------------------------------------------------------------- names

_BAD = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
_RESERVED = {"CON", "PRN", "AUX", "NUL", *(f"COM{i}" for i in range(1, 10)), *(f"LPT{i}" for i in range(1, 10))}
_EMAIL = re.compile(r"[\w.+-]+@[\w-]+(\.[\w-]+)+")


def safe_name(s: str, limit: int) -> str:
    """Windows-safe file/folder name: no illegal chars, no trailing dot/space, no reserved device names."""
    s = _BAD.sub("_", (s or "").strip())[:limit].rstrip(" .")
    if not s:
        s = "_"
    return f"_{s}" if s.split(".")[0].upper() in _RESERVED else s


def owner_address(store_name: str) -> str:
    """Exchange store names carry the owner's SMTP ("x@y.org", "Online Archive - x@y.org")."""
    m = _EMAIL.search(store_name or "")
    return m.group(0) if m else ""


def mailbox_root(dest: str, folder_path: str) -> str:
    """<dest>/<Mailbox>: holds the year folders and that mailbox's index. Index paths are relative to it."""
    return os.path.join(dest, safe_name(folder_path.partition("/")[0], 60))


def target_path(dest: str, year: int, category: str, folder_path: str, when, subject: str) -> str:
    mailbox, *folders = [safe_name(p, 60) for p in folder_path.split("/")]
    folder_dir = os.path.join(dest, mailbox, str(year), safe_name(category, 60), *folders)
    stamp = when.strftime("%Y-%m-%d %H%M") if when else "0000-00-00 0000"
    room = MAX_PATH - len(folder_dir) - len(stamp) - 8   # sep + " - " + ".msg"
    name = f"{stamp} - {safe_name(subject, min(room, 100))}" if room > 10 else stamp
    path = os.path.join(folder_dir, name + ".msg")
    n = 2
    while os.path.exists(path) or path in _reserved:  # same minute + subject: keep both
        path = os.path.join(folder_dir, f"{name} ({n}).msg")
        n += 1
    return path


# Paths picked by workers but not yet written: two workers must never choose the same name.
_reserved: set[str] = set()
_path_lock = threading.Lock()

# ---------------------------------------------------------------- properties

def _props(obj, tags) -> list:
    """GetProps -> values, None where missing/error (e.g. headers too large to return inline)."""
    from win32com.mapi import mapitags as T

    return [None if T.PROP_TYPE(t) == T.PT_ERROR else v for t, v in obj.GetProps(tags, 0)[1]]


def _rows(table, tags) -> list[list]:
    from win32com.mapi import mapi, mapitags as T

    return [[None if T.PROP_TYPE(t) == T.PT_ERROR else v for t, v in r]
            for r in mapi.HrQueryAllRows(table, tags, None, None, 0)]


def _smtp(addrtype, email, smtp) -> str:
    return smtp or (email if (addrtype or "").upper() == "SMTP" else "") or ""


def _describe(src, size: int) -> tuple[EmailInfo, dict]:
    """Read what the category rules and the index need from an open message."""
    from win32com.mapi import mapitags as T

    (subject, delivered, submitted, created, cls, headers, s_name, s_type, s_email, s_smtp, to, cc) = _props(
        src, (T.PR_SUBJECT_W, PR_MESSAGE_DELIVERY_TIME, PR_CLIENT_SUBMIT_TIME, T.PR_CREATION_TIME,
              PR_MESSAGE_CLASS_W, PR_TRANSPORT_MESSAGE_HEADERS_W, PR_SENDER_NAME_W, PR_SENDER_ADDRTYPE_W,
              PR_SENDER_EMAIL_ADDRESS_W, PR_SENDER_SMTP_ADDRESS_W, PR_DISPLAY_TO_W, PR_DISPLAY_CC_W))
    recips = _rows(src.GetRecipientTable(0), (PR_ADDRTYPE_W, PR_EMAIL_ADDRESS_W, PR_SMTP_ADDRESS_W))
    atts = _rows(src.GetAttachmentTable(0), (T.PR_ATTACH_NUM, PR_ATTACH_LONG_FILENAME_W, T.PR_DISPLAY_NAME_W,
                                             PR_ATTACH_MIME_TAG_W, PR_ATTACH_CONTENT_ID_W, PR_ATTACHMENT_HIDDEN))
    # A "real" attachment is one a person sees in the attachment bar: not hidden, and not an
    # inline image referenced from the HTML body (those carry a Content-ID), like signature logos.
    real = [a for a in atts if not a[5] and not (a[4] and (a[3] or "").lower().startswith("image/"))]
    info = EmailInfo(
        message_class=cls or "IPM.Note",
        sender_smtp=_smtp(s_type, s_email, s_smtp),
        sender_is_exchange=(s_type or "").upper() == "EX",
        recipients_smtp=[_smtp(*r) for r in recips],
        recipients_exchange=sum((r[0] or "").upper() == "EX" for r in recips),
        headers=headers or "",
        size=size,
        real_attachments=len(real),
    )
    meta = {
        "subject": subject or "",
        "when": next((d for d in map(local_date, (delivered, submitted, created)) if d), None),
        "from_name": s_name or "",
        "to": to or "",
        "cc": cc or "",
        "attachments": [a[1] or a[2] or "" for a in real],
        "attach_count": len(atts),   # all attachments: what the .msg must contain to be verified
    }
    return info, meta


# ---------------------------------------------------------------------- .msg

def _write_msg(src, path: str):
    """Copy every property, recipient and attachment of `src` into a new .msg file."""
    import pythoncom
    from win32com import storagecon as S
    from win32com.mapi import mapi

    stg = pythoncom.StgCreateDocfile(path, S.STGM_CREATE | S.STGM_READWRITE | S.STGM_SHARE_EXCLUSIVE | S.STGM_TRANSACTED, 0)
    pythoncom.WriteClassStg(stg, mapi.CLSID_MailMessage)
    # Session 0 (NULL): pywin32 passes the IMsg session as a 32-bit long, which would truncate a 64-bit pointer.
    dst = mapi.OpenIMsgOnIStg(0, None, stg, None, 0, mapi.MAPI_UNICODE)
    dst.SetProps([(PR_STORE_SUPPORT_MASK, STORE_UNICODE_OK)])  # store strings as Unicode
    src.CopyTo([], None, 0, None, mapi.IID_IMessage, dst, 0)
    dst.SaveChanges(0)
    stg.Commit(0)
    # Returning drops dst/stg, which closes the file before it is reopened for verification.


def read_back(path: str) -> tuple[str, int]:
    """Reopen a .msg: (subject, attachment count). Raises if the file isn't a readable message."""
    import pythoncom
    from win32com import storagecon as S
    from win32com.mapi import mapi
    from win32com.mapi import mapitags as T

    stg = pythoncom.StgOpenStorage(path, None, S.STGM_READ | S.STGM_SHARE_EXCLUSIVE, None, 0)
    msg = mapi.OpenIMsgOnIStg(0, None, stg, None, 0, mapi.MAPI_UNICODE)
    subject, = _props(msg, (T.PR_SUBJECT_W,))
    return subject or "", len(_rows(msg.GetAttachmentTable(0), (T.PR_ATTACH_NUM,)))


def _open_msg_file(path: str):
    """Open a .msg on disk read-only as an IMessage (keep the returned storage alive while using it)."""
    import pythoncom
    from win32com import storagecon as S
    from win32com.mapi import mapi

    stg = pythoncom.StgOpenStorage(path, None, S.STGM_READ | S.STGM_SHARE_EXCLUSIVE, None, 0)
    return stg, mapi.OpenIMsgOnIStg(0, None, stg, None, 0, mapi.MAPI_UNICODE)


def _describe_file(path: str, size: int) -> tuple[EmailInfo, dict]:
    """_describe on the local copy: everything after CopyTo is read from disk, not the server."""
    stg, msg = _open_msg_file(path)
    return _describe(msg, size)   # stg/msg are released on return, closing the file


def backup_one(store, eid: bytes, size: int, check: tuple[str, bool] | None, dest: str, year: int,
               folder_path: str, me: str, internal: set[str], tmp_dir: str) -> dict:
    """Save one email, verify it, return its index record. Raises on any failure.

    Only two things touch the server: opening the item and CopyTo (body, recipients, attachments).
    Naming, categorizing, verifying and the view all read the local copy. Verification checks the
    file reopens as a message whose subject and attachment flag match what the scan read in bulk.
    """
    import uuid
    from win32com.mapi import mapi

    part = os.path.join(tmp_dir, uuid.uuid4().hex + ".msg.part")
    t0 = time.perf_counter()
    try:
        src = store.OpenEntry(eid, None, mapi.MAPI_DEFERRED_ERRORS)
        _write_msg(src, part)          # the server work: CopyTo pulls the whole item
        del src
        t1 = time.perf_counter()
        info, meta = _describe_file(part, size)
        if check is not None:
            want_subject, want_att = check
            # Tables return strings cut at 255 characters, so compare that much.
            if meta["subject"][:255] != (want_subject or "")[:255]:
                raise ValueError("verificação falhou: o assunto do .msg não confere com o da caixa")
            if want_att and not meta["attach_count"]:
                raise ValueError("verificação falhou: o email tem anexos e o .msg não")
        category, tags = classify(info, me, internal)
        with _path_lock:
            path = target_path(dest, year, category, folder_path, meta["when"], meta["subject"])
            _reserved.add(path)
        os.makedirs(os.path.dirname(path), exist_ok=True)
        os.replace(part, path)         # same volume: a rename, and the final name only appears when verified
        t2 = time.perf_counter()
    except BaseException:
        try:
            os.remove(part)
        except OSError:
            pass
        raise
    # The view is a convenience: the verified .msg is the backup, so a view failure doesn't fail it.
    view_path, preview, text = path[:-4] + ".html", "", ""
    try:
        preview, text = view.from_msg_file(path, view_path)
    except Exception:
        view_path = ""
    t3 = time.perf_counter()
    mailbox, _, folder = folder_path.partition("/")
    root = mailbox_root(dest, folder_path)
    return {
        "id": index.email_id(eid), "date": meta["when"].isoformat(timespec="minutes") if meta["when"] else "",
        "year": year, "mailbox": mailbox, "folder": folder, "category": category, "tags": tags,
        "from_name": meta["from_name"], "from": info.sender_smtp, "to": meta["to"], "cc": meta["cc"],
        "subject": meta["subject"], "attachments": meta["attachments"], "size": size,
        "file": os.path.relpath(path, root).replace(os.sep, "/"), "deleted": False,
        "view": os.path.relpath(view_path, root).replace(os.sep, "/") if view_path else "", "preview": preview, "text": text,
        "backed_up": time.strftime("%Y-%m-%dT%H:%M"),
        "_t": {"server": t1 - t0, "local": t2 - t1, "view": t3 - t2},
    }


def _ensure_view(root: str, rec: dict) -> bool:
    """Give an older catalogued backup its view file. True when the record changed."""
    if rec.get("view") and "text" in rec and os.path.exists(os.path.join(root, rec["view"])):
        return False
    msg_path = os.path.join(root, rec["file"])
    view_path = msg_path[:-4] + ".html"
    try:
        rec["preview"], rec["text"] = view.from_msg_file(msg_path, view_path)
        rec["view"] = os.path.relpath(view_path, root).replace(os.sep, "/")
        return True
    except Exception:
        return False


def _still_there(root: str, rec: dict | None) -> bool:
    """A catalogued backup counts only if its file still exists and still opens with the same subject."""
    if not rec or not rec.get("file"):
        return False
    path = os.path.join(root, rec["file"])
    try:
        return os.path.exists(path) and read_back(path)[0] == rec.get("subject", "")
    except Exception:
        return False


# ---------------------------------------------------------------------- workers

_local = threading.local()
_generation = [0]   # bumped after a lost connection: each worker logs on again before its next email


def is_network_error(e: BaseException) -> bool:
    """True when a MAPI/COM error means the connection to Exchange dropped, not that this email is bad."""
    args = getattr(e, "args", ())
    codes = list(args[:1])
    if len(args) > 2 and isinstance(args[2], tuple) and len(args[2]) > 5:
        codes.append(args[2][5])   # the scode inside a COM excepinfo
    return any(isinstance(c, int) and (c & 0xFFFFFFFF) in NETWORK_ERRORS for c in codes)


def _wait_for_server(st: Stats, progress, cancel: threading.Event, attempt: int, error) -> bool:
    """Count down before try number `attempt` + 1, on screen so it never looks frozen.

    False means give up: out of tries, Stop pressed, or the run is already stopping.
    True means retry: workers and the caller must open fresh sessions (the old ones may be dead).
    """
    if attempt >= len(RETRY_DELAYS) or st.stopped or cancel.is_set():
        return False
    phase = st.phase
    st.last_error = f"{st.folder}: sem conexão com o Exchange: {error}"
    for left in range(RETRY_DELAYS[attempt], 0, -1):
        st.phase = f"Sem conexão com o Exchange: tentando de novo em {left} s ({attempt + 1} de {len(RETRY_DELAYS)})"
        progress(st)
        if cancel.wait(1):
            st.phase = phase
            return False
    st.phase = phase
    _generation[0] += 1
    return True


def _worker_init():
    """Each pool thread gets its own COM apartment; its MAPI session is opened on first use (see _one)."""
    import pythoncom

    pythoncom.CoInitialize()


def _one(seid, eid, size, check, dest, year, folder_path, owner, internal, root, rec, tmp_dir) -> tuple[str, dict]:
    """Pool task: reuse a still-valid backup of this email, or make and verify a new one."""
    if _still_there(root, rec):
        rec = dict(rec)
        return ("upgraded" if _ensure_view(root, rec) else "already"), rec
    # Own session and stores per thread (MAPI objects aren't shared); a new one after each reconnect.
    if getattr(_local, "gen", None) != _generation[0]:
        _local.session, _local.stores, _local.gen = mapi_session(), {}, _generation[0]
    if seid not in _local.stores:
        _local.stores[seid] = open_store(_local.session, seid)[0]
    return "saved", backup_one(_local.stores[seid], eid, size, check, dest, year, folder_path, owner, internal, tmp_dir)


# ---------------------------------------------------------------------- delete

def _hard_delete(folder, ids: list[bytes], cancel: threading.Event | None = None, before_chunk=None):
    """DeleteMessages in chunks. before_chunk(chunk) runs before each call, so a caller knows what was tried."""
    for i in range(0, len(ids), DELETE_CHUNK):
        if cancel is not None and cancel.is_set():
            return
        chunk = ids[i:i + DELETE_CHUNK]
        if before_chunk:
            before_chunk(chunk)
        folder.DeleteMessages(chunk, 0, None, DELETE_HARD_DELETE)


def _still_in(folder, wanted: set[bytes]) -> dict[bytes, bytes]:
    """Which of `wanted` the folder holds right now, read fresh from the server: {scan ID: table entry ID}.

    Scan IDs are the table's long-term ID when the store has one, else PR_ENTRYID (as scanner.reader does).
    """
    from win32com.mapi import mapitags as T

    table = folder.GetContentsTable(0)
    table.SetColumns((T.PR_ENTRYID, PR_LONGTERM_ENTRYID_FROM_TABLE), 0)
    left = {}
    while rows := table.QueryRows(CHUNK, 0):
        for (_, eid), (tag, lt) in rows:
            key = eid if T.PROP_TYPE(tag) == T.PT_ERROR else lt
            if key in wanted:
                left[key] = eid
    return left


def confirm_deleted(folder, ids: list[bytes]) -> set[bytes]:
    """After _hard_delete: the ids the server still shows, after one more try with the table's own IDs.

    DeleteMessages reports a partial delete as a warning (MAPI_W_PARTIAL_COMPLETION), which pywin32
    returns as success, so reading the folder again is the only proof. The retry uses the entry ID the
    folder table gives now: the scan's long-term IDs open an item but may not delete it.
    """
    left = _still_in(folder, set(ids))
    if left:
        _hard_delete(folder, list(left.values()))
        left = _still_in(folder, set(left))
    return set(left)


# ---------------------------------------------------------------------- run

def run(job: Job, dest: str, delete_after: bool, progress: Callable[[Stats], None],
        cancel: threading.Event, internal_domains: set[str], me: str = "", workers: int = WORKERS,
        checks: dict | None = None) -> Stats:
    """Back up every email in `job`; with delete_after, hard-delete only the verified ones.

    Deletion happens per folder, right after that folder's backups, so a stop or
    crash midway leaves every deleted email with a verified .msg on disk.
    `me` is the primary mailbox's SMTP (for "mail I sent" rules); each store's own
    owner address is used when its name carries one. Call from a worker thread.
    """
    import pythoncom
    from concurrent.futures import ThreadPoolExecutor
    from win32com.mapi import mapi

    job = [j for j in job if j[3] == BACKUP or delete_after]   # PURGE never runs in a backup-only run
    st = Stats(total=sum(len(j[2]) for j in job), bytes_total=sum(s for j in job for _, s in j[2]))
    os.makedirs(dest, exist_ok=True)
    st.log_path = os.path.join(dest, time.strftime("MailSize-%Y%m%d-%H%M%S.csv"))
    checks = checks or {}
    # Work files live on the destination volume so moving a verified file into place is a rename.
    tmp_dir = os.path.join(dest, ".mailsize-tmp")
    os.makedirs(tmp_dir, exist_ok=True)
    pythoncom.CoInitialize()
    _reserved.clear()
    workers = max(1, min(int(workers), 16))
    pool = ThreadPoolExecutor(workers, initializer=_worker_init) if any(j[3] == BACKUP for j in job) else None
    try:
        conn: dict = {}   # this thread's MAPI session and stores; emptied after a lost connection

        def store_for(seid):
            if "session" not in conn:
                conn["session"] = mapi_session()
            if seid not in conn:
                conn[seid] = open_store(conn["session"], seid)[0]
            return conn[seid]

        consecutive = 0
        catalogs: dict[str, dict] = {}            # mailbox root -> id -> record
        writers: dict[str, index.Writer] = {}
        with open(st.log_path, "w", newline="", encoding="utf-8-sig") as f:  # BOM: Excel opens UTF-8 correctly
            log = csv.writer(f)
            log.writerow(["situação", "apagado", "ano", "categoria", "pasta", "arquivo", "assunto", "tamanho", "erro"])
            for year, (seid, feid, folder_path), messages, action in job:
                if st.stopped or cancel.is_set():
                    st.stopped = st.stopped or "cancelado pelo usuário"
                    break
                st.phase = "Fazendo backup" if action == BACKUP else "Apagando sem backup"
                st.folder = folder_path
                progress(st)
                store, attempt = None, 0
                while store is None:
                    try:
                        store = store_for(seid)
                    except Exception as e:
                        err = e
                        if not (is_network_error(e) and _wait_for_server(st, progress, cancel, attempt, e)):
                            break
                        attempt += 1
                        conn.clear()
                if store is None:
                    e = err
                    if cancel.is_set():
                        st.stopped = "cancelado pelo usuário"
                        break
                    if is_network_error(e):    # waited it out and still offline: every next folder would fail too
                        st.stopped, st.last_error = OFFLINE_STOP, f"{folder_path}: {e}"
                        break
                    for _, size in messages:
                        log.writerow(["erro", "não", year, "", folder_path, "", "", size, f"falha ao abrir a caixa: {e}"])
                        st.errors += 1
                        st.done += 1
                        st.bytes_done += size
                    st.last_error = f"{folder_path}: {e}"
                    continue

                if action == PURGE:
                    _purge(store, feid, year, folder_path, messages, st, log, cancel, progress)
                    f.flush()
                    continue

                owner = owner_address(folder_path.partition("/")[0]) or me
                root = mailbox_root(dest, folder_path)
                if root not in catalogs:
                    os.makedirs(root, exist_ok=True)
                    catalogs[root], writers[root] = index.load(root), index.Writer(root)
                catalog, idx = catalogs[root], writers[root]

                verified: list[tuple[bytes, dict]] = []   # (entry id, index record), safe to delete
                errors: list[list] = []
                # Hand out a window of emails at a time so Stop and the error limit react within seconds.
                window = workers * 8
                for i in range(0, len(messages), window):
                    if cancel.is_set():
                        st.stopped = "cancelado pelo usuário"
                    if st.stopped:
                        break
                    pending, attempt = messages[i:i + window], 0
                    while pending:
                        batch = [(eid, size, pool.submit(_one, seid, eid, size, checks.get(eid), dest, year, folder_path,
                                                         owner, internal_domains, root,
                                                         catalog.get(index.email_id(eid)), tmp_dir))
                                 for eid, size in pending]
                        retry, lost = [], None
                        # Collect every result of the batch, even after a stop: finished copies are real backups.
                        for eid, size, fut in batch:
                            try:
                                status, rec = fut.result()
                                rec["_status"] = status
                                for k, v in rec.pop("_t", {}).items():
                                    st.timing[k] += v
                                if status == "saved":
                                    st.saved += 1
                                else:
                                    st.already += 1
                                verified.append((eid, rec))
                                consecutive = 0
                            except Exception as e:
                                if is_network_error(e):   # not this email's fault: try it again after reconnecting
                                    retry.append((eid, size))
                                    lost = e
                                    continue
                                st.errors += 1
                                consecutive += 1
                                st.last_error = f"{folder_path}: {e}"
                                errors.append(["erro", "não", year, "", folder_path, "", "", size, str(e)])
                                if consecutive >= MAX_CONSECUTIVE_ERRORS:
                                    st.stopped = f"{consecutive} erros seguidos, parado por segurança (veja o último erro)"
                            st.done += 1
                            st.bytes_done += size
                            progress(st)
                        pending = retry
                        if not pending:
                            break
                        # Tries are per window, so a long run that keeps moving never runs out of them.
                        if _wait_for_server(st, progress, cancel, attempt, lost):
                            attempt += 1
                            continue
                        if cancel.is_set():
                            st.stopped = "cancelado pelo usuário"
                        else:   # gave up: these were neither saved nor deleted
                            st.stopped = st.stopped or OFFLINE_STOP
                            for eid, size in pending:
                                st.errors += 1
                                st.done += 1
                                st.bytes_done += size
                                errors.append(["erro", "não", year, "", folder_path, "", "", size,
                                               f"sem conexão com o Exchange: {lost}"])
                            progress(st)
                        break

                # Delete only what this folder verified, even when stopping: those emails are safely on disk.
                # "Deleted" means the server no longer shows it (confirm_deleted), not that the call returned.
                gone: set[bytes] = set()
                reason = ""
                if delete_after and verified:
                    st.phase = "Apagando emails já salvos"
                    progress(st)
                    ids = [e for e, _ in verified]
                    attempt = 0
                    while True:
                        try:   # a retry deletes everything again: already-gone IDs are only a warning
                            folder = store_for(seid).OpenEntry(feid, None, mapi.MAPI_MODIFY | mapi.MAPI_DEFERRED_ERRORS)
                            _hard_delete(folder, ids)
                            gone, reason = set(ids) - confirm_deleted(folder, ids), NOT_DELETED
                            break
                        except Exception as e:
                            if is_network_error(e) and _wait_for_server(st, progress, cancel, attempt, e):
                                attempt += 1
                                conn.clear()
                                continue
                            reason = f"não apagado: falha ao apagar: {e}"
                            try:   # part may have gone before the failure: ask the server what is left
                                folder = store_for(seid).OpenEntry(feid, None, mapi.MAPI_DEFERRED_ERRORS)
                                gone = set(ids) - set(_still_in(folder, set(ids)))
                            except Exception:
                                pass   # unknown: report none as deleted (the safe side to be wrong on)
                            break
                    st.deleted += len(gone)
                    if kept := len(ids) - len(gone):
                        st.errors += kept
                        st.last_error = f"{folder_path}: {kept} email(s) salvos e {reason}"
                    progress(st)

                # Catalog + log after the delete step, so both say what was really deleted.
                for eid, rec in verified:
                    status = rec.pop("_status")
                    deleted = eid in gone
                    if deleted:
                        rec["deleted"] = True
                    if status in ("saved", "upgraded") or deleted:
                        idx.add(rec)
                    status = "already" if status == "upgraded" else status
                    log.writerow([STATUS_LABEL[status], "sim" if deleted else "não", year,
                                  CATEGORY_LABEL.get(rec["category"], rec["category"]), folder_path,
                                  rec["file"], rec["subject"], rec["size"],
                                  "" if deleted or not delete_after else reason])
                log.writerows(errors)
                idx.flush()
                f.flush()
        for w in writers.values():
            w.close()
        st.phase = "Gerando o índice"
        progress(st)
        # One index per mailbox, next to its year folders; the first one is what "Open index" opens.
        pages = [index.write_html(r) for r in catalogs]
        st.index_path = pages[0] if pages else ""
        st.phase = "Interrompido" if st.stopped else "Concluído"
        progress(st)
        return st
    finally:
        if pool:
            pool.shutdown(wait=True)
        shutil.rmtree(tmp_dir, ignore_errors=True)  # only unverified leftovers can be in there
        pythoncom.CoUninitialize()


def _purge(store, feid, year, folder_path, messages, st: Stats, log, cancel, progress):
    """Hard-delete a whole folder selection without backup, checking Stop between chunks.

    Like the backup path, an email counts as deleted only when the server no longer shows it.
    """
    from win32com.mapi import mapi

    try:
        folder = store.OpenEntry(feid, None, mapi.MAPI_MODIFY | mapi.MAPI_DEFERRED_ERRORS)
    except Exception as e:
        st.errors += len(messages)
        st.last_error = f"{folder_path}: {e}"
        log.writerow(["erro", "não", year, "", folder_path, "", "", "", f"falha ao abrir a pasta: {e}"])
        return
    sizes = dict(messages)
    tried: list[bytes] = []

    def before_chunk(chunk):
        tried.extend(chunk)
        st.done += len(chunk)
        st.bytes_done += sum(sizes[e] for e in chunk)
        progress(st)

    reason = NOT_DELETED
    try:
        _hard_delete(folder, [e for e, _ in messages], cancel, before_chunk)
        left = confirm_deleted(folder, tried)
    except Exception as e:
        reason = f"não apagado: falha ao apagar: {e}"
        try:   # part may have gone before the failure: ask the server what is left
            left = set(_still_in(folder, set(tried)))
        except Exception:
            left = set(tried)
    if cancel.is_set():
        st.stopped = "cancelado pelo usuário"
    for eid in tried:
        ok = eid not in left
        if ok:
            st.purged += 1
        else:
            st.errors += 1
        log.writerow(["apagado sem backup" if ok else "erro", "sim" if ok else "não", year, "", folder_path,
                      "", "", sizes[eid], "" if ok else reason])
    if left:
        st.last_error = f"{folder_path}: {len(left)} email(s) {reason}"
    progress(st)


def build_job(targets: dict[int, dict[FolderKey, list[tuple[bytes, int]]]],
              actions: dict[tuple[int, FolderKey], str]) -> Job:
    """Folders with an action, oldest year first; within a year, backups before purges."""
    return sorted(((y, key, targets[y][key], act) for (y, key), act in actions.items()
                   if act in (BACKUP, PURGE) and targets.get(y, {}).get(key)),
                  key=lambda j: (j[0], j[3] != BACKUP, j[1][2]))
