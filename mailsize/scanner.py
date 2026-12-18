"""Outlook scan: sums email count and size per year across every store/folder.

Two readers, same output:

* **MAPI, online** (default). Extended MAPI through pywin32 opens each store
  with MDB_ONLINE, which bypasses Outlook's cached-mode OST and reads the
  server. Needed because cached mode only keeps the last N months offline
  ("Mail to keep offline"), so the OST undercounts older years.
* **Outlook COM, local** (fallback when MAPI logon fails). Folder.GetTable()
  + Table.GetArray() over whatever the OST/PST holds.

Both read rows in bulk from folder tables, never opening individual items.
"""
from __future__ import annotations

import threading
from collections import defaultdict
from dataclasses import dataclass, field
from typing import Callable, Iterator

CHUNK = 2000              # rows per table read
NULL_YEAR = 4501          # Outlook COM returns 4501-01-01 for "no date"
MDB_ONLINE = 0x100        # OpenMsgStore flag: skip the cached-mode OST (not exported by pywin32)
# Exchange tables may return *short-term* PR_ENTRYIDs, valid only in the session that read them.
# Backup/delete run in a new session, so ask for the long-term ID too and prefer it.
PR_LONGTERM_ENTRYID_FROM_TABLE = 0x66700102

# Row shape used by both readers: (size, delivery/received, submitted/sent, created[, entry id]).
Row = tuple
FolderReader = Callable[[], Iterator[list[Row]]]
# Where a message lives, enough to reopen it from a fresh MAPI session: (store eid, folder eid, path).
FolderKey = tuple[bytes, bytes, str]


@dataclass
class YearTotal:
    count: int = 0
    bytes: int = 0


@dataclass
class ScanResult:
    years: dict[int, YearTotal] = field(default_factory=lambda: defaultdict(YearTotal))
    skipped: list[str] = field(default_factory=list)   # "store/folder: error"
    sources: list[str] = field(default_factory=list)   # "store: server" / "store: local cache"
    # year -> folder -> [(entry id, size)]. Only filled by the MAPI reader, the only one that can back up/delete.
    targets: dict[int, dict[FolderKey, list[tuple[bytes, int]]]] = field(
        default_factory=lambda: defaultdict(lambda: defaultdict(list)))
    # Folders shown for completeness but never backed up or deleted: folder -> reason shown in the window.
    locked: dict[FolderKey, str] = field(default_factory=dict)
    kinds: dict[FolderKey, str] = field(default_factory=dict)   # folder -> container class (IPF.Appointment…)
    # entry id -> (subject, has attachments), read in bulk with the scan. The backup checks each written
    # .msg against these instead of asking the server again per email (each extra round trip costs ~0.2 s).
    checks: dict[bytes, tuple[str, bool]] = field(default_factory=dict)
    primary: str = ""   # display name of the profile's default store: the signed-in person's own mailbox
    deletable: bool = False
    cancelled: bool = False

    @property
    def total(self) -> YearTotal:
        t = YearTotal()
        for y in self.years.values():
            t.count += y.count
            t.bytes += y.bytes
        return t


# progress(done_items, total_items, current_folder_path)
Progress = Callable[[int, int, str], None]


def local_date(v):
    """MAPI dates are UTC (tz-aware), COM dates already local: return local datetime, or None for no date."""
    y = getattr(v, "year", None)
    if not y or y == NULL_YEAR:
        return None
    return v.astimezone() if v.tzinfo else v


def _year(row: Row) -> int | None:
    """Local-time year of the first real date among received, sent, created (drafts have no received date)."""
    for v in row[1:4]:
        if d := local_date(v):
            return d.year
    return None


# ---------------------------------------------------------------- MAPI (server)

def mapi_session():
    """MAPI logon to the default Outlook profile. Needed once per thread that uses MAPI."""
    from win32com.mapi import mapi

    mapi.MAPIInitialize(None)
    return mapi.MAPILogonEx(0, "", "", mapi.MAPI_EXTENDED | mapi.MAPI_USE_DEFAULT | mapi.MAPI_NO_MAIL)


def open_store(session, seid):
    """Open a store from the server (MDB_ONLINE); stores that refuse it (PSTs…) open normally.

    Returns (store, "server" | "local cache"); raises the last error if both fail.
    """
    from win32com.mapi import mapi

    err = None
    for flags, source in ((MDB_ONLINE, "servidor"), (0, "cópia local")):
        try:
            return session.OpenMsgStore(0, seid, None, flags | mapi.MDB_NO_DIALOG | mapi.MAPI_BEST_ACCESS), source
        except Exception as e:
            err = e
    raise err


PR_ATTR_HIDDEN, PR_FOLDER_TYPE, FOLDER_SEARCH = 0x10F4000B, 0x36010003, 2
# Exchange's hidden recycle bin under the store root (server-side names, not localized).
RECOVERABLE_NAMES = {"recoverable items", "itens recuperáveis"}
LOCK_SYSTEM = "sistema (só leitura)"
LOCK_RECOVERABLE = "servidor apaga sozinho (só leitura)"


def _mapi_folders(result: ScanResult) -> list[tuple[str, FolderReader | Exception, int, FolderKey | None]]:
    """Log on to the default Outlook profile and list every folder of every store that holds items.

    Every store in the profile counts: primary mailbox, Online Archive, shared mailboxes and other
    accounts. Inside each one: the whole visible tree (mail, calendar, contacts, tasks, notes: all
    of it uses quota), plus hidden system folders and Recoverable Items, which are counted but
    locked. Search folders are skipped: they only point at items that live in other folders.
    """
    from win32com.mapi import mapi
    from win32com.mapi import mapitags as T

    PR_MESSAGE_DELIVERY_TIME, PR_CLIENT_SUBMIT_TIME = 0x0E060040, 0x00390040
    COLS = (T.PR_MESSAGE_SIZE, PR_MESSAGE_DELIVERY_TIME, PR_CLIENT_SUBMIT_TIME, T.PR_CREATION_TIME,
            T.PR_ENTRYID, PR_LONGTERM_ENTRYID_FROM_TABLE, T.PR_SUBJECT_W, T.PR_HASATTACH)

    session = mapi_session()

    def val(prop):
        """(tag, value) -> value, or None when the property is missing (PT_ERROR)."""
        tag, v = prop
        return None if T.PROP_TYPE(tag) == T.PT_ERROR else v

    def reader(store, eid) -> FolderReader:
        def read():
            table = store.OpenEntry(eid, None, mapi.MAPI_DEFERRED_ERRORS).GetContentsTable(0)
            table.SetColumns(COLS, 0)
            while rows := table.QueryRows(CHUNK, 0):
                # Long-term ID when the store provides it (Exchange), else PR_ENTRYID (PSTs: already long-term).
                yield [(*(val(p) for p in r[:4]), val(r[5]) or val(r[4]), val(r[6]) or "", bool(val(r[7])))
                       for r in rows]
        return read

    folders = []
    PR_DEFAULT_STORE = 0x3400000B
    stores = mapi.HrQueryAllRows(session.GetMsgStoresTable(0),
                                 (T.PR_ENTRYID, T.PR_DISPLAY_NAME_W, PR_DEFAULT_STORE), None, None, 0)
    for (_, seid), (_, sname), default in stores:
        if val(default):
            result.primary = sname
        try:
            store, source = open_store(session, seid)
        except Exception as e:
            result.skipped.append(f"{sname}: {e}")
            continue
        result.sources.append(f"{sname}: {source}")
        cols = (T.PR_ENTRYID, T.PR_DISPLAY_NAME_W, T.PR_CONTENT_COUNT, T.PR_DEPTH,
                PR_LONGTERM_ENTRYID_FROM_TABLE, PR_ATTR_HIDDEN, PR_FOLDER_TYPE, T.PR_CONTAINER_CLASS_W)

        def subtree(parent_eid, prefix: list[str], lock: str):
            """Every folder below parent_eid; hidden ones get LOCK_SYSTEM unless a lock is already given."""
            parent = store.OpenEntry(parent_eid, None, mapi.MAPI_DEFERRED_ERRORS)
            rows = mapi.HrQueryAllRows(parent.GetHierarchyTable(mapi.CONVENIENT_DEPTH), cols, None, None, 0)
            stack: list[str] = []  # CONVENIENT_DEPTH lists parents before children, with depth 1..n
            hidden_at = None       # depth of the nearest hidden ancestor: its whole subtree is system data
            for r in rows:
                eid, name, count, depth, lt_eid, hidden, ftype, cls = (val(p) for p in r)
                depth = depth or 1
                stack = stack[:depth - 1] + [name or "?"]
                if hidden_at is not None and depth <= hidden_at:
                    hidden_at = None
                if hidden and hidden_at is None:
                    hidden_at = depth
                if ftype == FOLDER_SEARCH:
                    continue
                path = "/".join([sname, *prefix, *stack])
                key = (seid, lt_eid or eid, path)
                if lock or hidden_at is not None:
                    result.locked[key] = lock or LOCK_SYSTEM
                result.kinds[key] = cls or "IPF.Note"
                folders.append((path, reader(store, lt_eid or eid), count or 0, key))

        try:
            # IPM subtree = "Top of Information Store": everything the user sees in Outlook.
            (_, ipm), = store.GetProps((T.PR_IPM_SUBTREE_ENTRYID,), 0)[1]
            subtree(ipm, [], "")
        except Exception as e:
            result.skipped.append(f"{sname}: {e}")
            continue
        try:
            # Recoverable Items hangs off the store root, outside what Outlook shows.
            root = store.OpenEntry(None, None, mapi.MAPI_DEFERRED_ERRORS)
            for r in mapi.HrQueryAllRows(root.GetHierarchyTable(0), (T.PR_ENTRYID, T.PR_DISPLAY_NAME_W),
                                         None, None, 0):
                eid, name = (val(p) for p in r)
                if (name or "").lower() in RECOVERABLE_NAMES:
                    subtree(eid, ["Itens Recuperáveis (servidor)"], LOCK_RECOVERABLE)
        except Exception as e:
            result.skipped.append(f"{sname}/Itens Recuperáveis: {e}")
    return folders


# ------------------------------------------------------------ COM (local cache)

def _com_rows(arr) -> list[Row]:
    """Normalise Table.GetArray output to a list of rows.

    The docs index it as (column, row), but how pywin32 nests the 2-D
    SAFEARRAY isn't something to rely on. Size is column 0 and always an
    int, so if the first tuple is all ints it is the Size *column*.
    """
    if not arr:
        return []
    if len(arr) == 4 and all(isinstance(v, int) for v in arr[0]):
        return list(zip(*arr))
    return list(arr)


def _com_folders(result: ScanResult) -> list[tuple[str, FolderReader | Exception, int, None]]:
    import win32com.client

    ns = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")

    def reader(folder) -> FolderReader:
        def read():
            table = folder.GetTable()
            table.Columns.RemoveAll()
            for c in ("Size", "ReceivedTime", "SentOn", "CreationTime"):
                table.Columns.Add(c)
            while not table.EndOfTable and (rows := _com_rows(table.GetArray(CHUNK))):
                yield rows
        return read

    def walk(folder, path, out):
        try:
            if folder.DefaultItemType == 0:  # olMailItem
                out.append((path, reader(folder), folder.Items.Count, None))
            for sub in folder.Folders:
                walk(sub, f"{path}/{sub.Name}", out)
        except Exception as e:  # inaccessible shared/public folders raise here
            out.append((path, e, 0, None))

    folders: list = []
    for store in ns.Stores:
        try:
            root = store.GetRootFolder()
        except Exception as e:
            result.skipped.append(f"{store.DisplayName}: {e}")
            continue
        result.sources.append(f"{store.DisplayName}: cópia local")
        walk(root, store.DisplayName, folders)
    return folders


# ------------------------------------------------------------------- driver

def scan(progress: Progress, cancel: threading.Event) -> ScanResult:
    """Run the full scan. Call from a worker thread (it initialises COM/MAPI itself)."""
    import pythoncom

    pythoncom.CoInitialize()
    try:
        result = ScanResult()
        progress(0, 0, "Listando pastas…")
        from mailsize.environment import check

        env = check()
        if not env.classic_outlook:
            # Without classic Outlook, MAPI/COM can block on a hidden "no mail client" dialog: stop clearly instead.
            raise RuntimeError(env.problems[0])
        try:
            if env.bitness_mismatch:
                # MAPI would load Office DLLs of the other bitness and fail; say why instead of a raw COM error.
                raise RuntimeError(env.problems[-1])
            folders = _mapi_folders(result)
            result.deletable = True
        except Exception as e:
            # MAPI logon failed (no MAPI provider, profile prompt…): count what Outlook has locally.
            result.skipped.append(f"Leitura do servidor indisponível, usando só a cópia local: {e}")
            result.sources.clear()
            folders = _com_folders(result)

        total = sum(f[2] for f in folders)
        done = expected = 0
        for path, read, n, key in folders:
            expected += n
            if cancel.is_set():
                break
            if isinstance(read, Exception):
                result.skipped.append(f"{path}: {read}")
                continue
            progress(done, total, path)
            try:
                for rows in read():
                    for row in rows:
                        y = _year(row)
                        if y is None:
                            continue
                        t = result.years[y]
                        t.count += 1
                        t.bytes += int(row[0] or 0)
                        if key and len(row) > 4 and row[4]:
                            result.targets[y][key].append((row[4], int(row[0] or 0)))
                            result.checks[row[4]] = (row[5], row[6])
                    done += len(rows)
                    progress(done, total, path)
                    if cancel.is_set():
                        break
            except Exception as e:
                result.skipped.append(f"{path}: {e}")
            # Counts can differ from the table (hidden items, errors); resync the bar.
            done = max(done, expected)
        result.cancelled = cancel.is_set()
        return result
    finally:
        pythoncom.CoUninitialize()

