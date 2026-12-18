"""Readable copy of an email for the index's reading pane: <name>.html next to <name>.msg.

Works on any IMessage (the server copy, or a .msg reopened from disk), so old
backups can get their view files later without touching the mailbox.

Body source, best first: PR_HTML; HTML encapsulated in compressed RTF; plain text.
Inline images (cid: references, e.g. signatures, pasted screenshots) are embedded
as data: URIs so the page needs nothing else. A Content-Security-Policy blocks
scripts and remote content: emails can't run code or load tracking pixels.
"""
from __future__ import annotations

import base64
import html as htmlmod
import re

PR_HTML, PR_RTF_COMPRESSED, PR_BODY_W = 0x10130102, 0x10090102, 0x1000001F
PR_INTERNET_CPID = 0x3FDE0003
PR_ATTACH_DATA_BIN, PR_ATTACH_CONTENT_ID_W, PR_ATTACH_MIME_TAG_W = 0x37010102, 0x3712001F, 0x370E001F
MAX_INLINE_IMAGE = 3 * 1024 * 1024    # per image; larger ones stay as broken links (still in the .msg)
MAX_INLINE_TOTAL = 10 * 1024 * 1024   # per email, keeps view files small
PREVIEW_CHARS = 180
TEXT_CHARS = 20000   # body text kept for the index's full-text search; long threads are mostly quoted repeats

_HEAD = ('<!DOCTYPE html><meta charset="utf-8">'
         '<meta http-equiv="Content-Security-Policy" content="default-src \'none\'; img-src data:; '
         'style-src \'unsafe-inline\'; font-src data:">'
         '<base target="_blank">'
         '<style>body{font:14px/1.55 "Segoe UI",system-ui,-apple-system,sans-serif;margin:20px 24px;color:#1b1f24;word-wrap:break-word}'
         'img{max-width:100%;height:auto}pre{white-space:pre-wrap;font:inherit}a{color:#0f6cbd}'
         'blockquote{margin:8px 0;padding-left:12px;border-left:3px solid #d5d9de;color:#4a525c}'
         'table{max-width:100%}hr{border:0;border-top:1px solid #e2e5e9}</style>\n')
# Our charset/CSP come first: browsers take the first charset declaration and
# hoist these into <head> even when the email brings its own <html><head>.

_TAGS = re.compile(r"<(script|style|head)\b.*?</\1\s*>|<[^>]+>", re.I | re.S)
_SPACE = re.compile(r"\s+")


def _stream(obj, tag) -> bytes | None:
    """Whole value of a (possibly large) binary/string property, or None when absent."""
    import pythoncom

    try:
        stm = obj.OpenProperty(tag, pythoncom.IID_IStream, 0, 0)
    except Exception:
        return None
    return _drain(stm)


def _drain(stm) -> bytes:
    chunks = []
    while chunk := stm.Read(1 << 20):
        chunks.append(chunk)
    return b"".join(chunks)


def _decode(raw: bytes, cpid: int | None) -> str:
    for enc in (f"cp{cpid}" if cpid and cpid != 65001 else "utf-8", "utf-8", "cp1252"):
        try:
            return raw.decode(enc)
        except (LookupError, UnicodeDecodeError):
            continue
    return raw.decode("utf-8", "replace")


def _body(msg) -> tuple[str, bool]:
    """(body, is_html)."""
    from win32com.mapi import mapi
    from win32com.mapi import mapitags as T

    tag, cpid = msg.GetProps((PR_INTERNET_CPID,), 0)[1][0]
    cpid = None if T.PROP_TYPE(tag) == T.PT_ERROR else cpid
    if raw := _stream(msg, PR_HTML):
        return _decode(raw.rstrip(b"\0"), cpid), True
    try:  # Outlook-authored mail often keeps HTML only inside the compressed RTF
        import pythoncom

        rtf = mapi.WrapCompressedRTFStream(msg.OpenProperty(PR_RTF_COMPRESSED, pythoncom.IID_IStream, 0, 0), 0)
        html = mapi.RTFStreamToHTML(rtf)
        if html and "<" in html:
            return html, True
    except Exception:
        pass
    raw = _stream(msg, PR_BODY_W)
    return (raw.decode("utf-16-le", "replace").rstrip("\0") if raw else ""), False


def _inline_images(msg, html: str) -> str:
    """Replace cid: references with data: URIs from the matching attachments."""
    from win32com.mapi import mapi
    from win32com.mapi import mapitags as T

    if "cid:" not in html.lower():
        return html
    rows = mapi.HrQueryAllRows(msg.GetAttachmentTable(0),
                               (T.PR_ATTACH_NUM, PR_ATTACH_CONTENT_ID_W, PR_ATTACH_MIME_TAG_W), None, None, 0)
    budget = MAX_INLINE_TOTAL
    for (_, num), (ctag, cid), (mtag, mime) in rows:
        if T.PROP_TYPE(ctag) == T.PT_ERROR or not cid:
            continue
        cid = cid.strip("<>")
        pattern = re.compile(r"cid:" + re.escape(cid), re.I)
        if not pattern.search(html):
            continue
        data = _stream(msg.OpenAttach(num, None, 0), PR_ATTACH_DATA_BIN)
        if not data or len(data) > min(MAX_INLINE_IMAGE, budget):
            continue
        budget -= len(data)
        mime = mime if T.PROP_TYPE(mtag) != T.PT_ERROR and mime else "image/png"
        uri = f"data:{mime};base64,{base64.b64encode(data).decode()}"
        html = pattern.sub(lambda _: uri, html)
    return html


def plain_text(body: str, is_html: bool) -> str:
    text = htmlmod.unescape(_TAGS.sub(" ", body)) if is_html else body
    return _SPACE.sub(" ", text).strip()


def render(msg) -> tuple[str, str, str]:
    """(view page HTML, preview, searchable text) for an open IMessage."""
    body, is_html = _body(msg)
    text = plain_text(body, is_html)
    if is_html:
        page = _HEAD + _inline_images(msg, body)
    else:
        page = _HEAD + f"<pre>{htmlmod.escape(body)}</pre>"
    return page, text[:PREVIEW_CHARS], text[:TEXT_CHARS]


def write(msg, path: str) -> tuple[str, str]:
    """Write the view page for `msg` to `path`; return (preview, searchable text)."""
    page, preview, text = render(msg)
    with open(path, "w", encoding="utf-8") as f:
        f.write(page)
    return preview, text


def from_msg_file(msg_path: str, view_path: str) -> tuple[str, str]:
    """Build a view page from a .msg on disk (for backups made before view files existed)."""
    import pythoncom
    from win32com import storagecon as S
    from win32com.mapi import mapi

    stg = pythoncom.StgOpenStorage(msg_path, None, S.STGM_READ | S.STGM_SHARE_EXCLUSIVE, None, 0)
    return write(mapi.OpenIMsgOnIStg(0, None, stg, None, 0, mapi.MAPI_UNICODE), view_path)
